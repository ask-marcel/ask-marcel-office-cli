import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { createCalendarAttachmentsFake } from '../../test-helpers/calendar-attachments-fake.ts';
import { textAttachment } from '../../test-helpers/draft-attachments-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * remove-calendar-draft-attachment between the plan and the write (an event
 * that is no longer a calendar draft, an attachment that changed, a failed
 * read or delete), and its undo, which attaches the file again only while
 * the event is a calendar draft.
 */

const NOTES = textAttachment('a1', 'notes.txt', 'Meeting notes.', { contentType: 'text/plain' });
const REMOVE = { eventId: 'ev-a', attachmentId: 'a1' };
const TARGET = '/me/events/ev-a/attachments/a1';
const SKIPPED = 'The item changed after the plan, so this run passes over it. Run the command again to see it as it is now.';

const withNotes = (): ReturnType<typeof createCalendarAttachmentsFake> => createCalendarAttachmentsFake([seededDraft('ev-a')], { 'ev-a': [NOTES] });
const writesOf = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

describe('remove-calendar-draft-attachment between the plan and the write', () => {
  it('passes over an event that got attendees after the plan, and deletes nothing', async () => {
    const calendar = withNotes();
    calendar.hooks.afterRead = (count) => {
      if (count === 1) calendar.edit('ev-a', { attendees: [{ emailAddress: { address: 'a@example.com' } }] });
    };
    expect((await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE))['skipped']).toMatchObject([{ target: TARGET, reason: SKIPPED }]);
    expect(writesOf(calendar.calls)).toEqual([]);
  });

  it('passes over an attachment that has another name now, and deletes nothing', async () => {
    const calendar = withNotes();
    // The second read of the event is the check just before the write: the plan has read the attachment.
    calendar.hooks.afterRead = (count) => {
      if (count === 2) calendar.files.set('ev-a', [{ ...NOTES, name: 'other.txt' }]);
    };
    expect((await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE))['skipped']).toMatchObject([{ target: TARGET, reason: SKIPPED }]);
    expect(writesOf(calendar.calls)).toEqual([]);
  });

  it('reports a failed read of the bytes or a failed delete, and keeps the file', async () => {
    for (const failing of [`GET ${TARGET}`, `DELETE ${TARGET}`]) {
      const calendar = withNotes();
      calendar.onCall = (call) => {
        if (call === `DELETE ${TARGET}` || calendar.paths.at(-1) === TARGET) calendar.failures.set(failing, { type: 'api_error', status: 503, message: 'Service unavailable.' });
      };
      expect((await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE))['error']).toEqual({ source: 'graph', message: 'Service unavailable.' });
      expect(calendar.files.get('ev-a')).toEqual([NOTES]);
    }
  });
});

describe('the undo of remove-calendar-draft-attachment', () => {
  const removed = async (): Promise<{ calendar: ReturnType<typeof createCalendarAttachmentsFake>; journal: ReturnType<typeof createRunJournalFake> }> => {
    const calendar = withNotes();
    const journal = createRunJournalFake();
    await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE, { journal });
    return { calendar, journal };
  };

  it('does not attach the file again to an event that is no longer a calendar draft', async () => {
    const { calendar, journal } = await removed();
    calendar.edit('ev-a', { subject: 'Budget review' });
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual([expect.stringMatching(/^changed: /)]);
    expect(calendar.calls.filter((call) => call.startsWith('UPLOAD'))).toEqual([]);
  });

  it('says missing for an event that is gone', async () => {
    const { calendar, journal } = await removed();
    calendar.events.delete('ev-a');
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual([expect.stringMatching(/^missing: /)]);
  });

  it('reports an upload that fails, and an upload that gives no id', async () => {
    const failed = await removed();
    failed.calendar.failures.set('UPLOAD /me/events/ev-a/attachments', { type: 'api_error', status: 413, message: 'Too large.' });
    expect(statusesOf(await undoWrite(failed.calendar.graph, failed.journal, true))).toEqual([expect.stringMatching(/^failed: .*Too large\./)]);
    const noId = await removed();
    noId.calendar.uploadWithoutId = true;
    const undone = await undoWrite(noId.calendar.graph, noId.journal, true);
    expect(undone.ok && undone.value.changes.map((change) => [change.status, change.now])).toEqual([['undone', undefined]]);
  });
});
