import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { createCalendarAttachmentsFake } from '../../test-helpers/calendar-attachments-fake.ts';
import { textAttachment } from '../../test-helpers/draft-attachments-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * add-calendar-draft-attachment between the plan and the write (an event that
 * is no longer a calendar draft, an upload with no id, a failed upload or
 * read), and its undo, which runs only while the event is a calendar draft
 * that still has the attachment with its name.
 */

const disk = (): ReturnType<typeof createLocalBytesFake> => createLocalBytesFake({ 'agenda.pdf': utf8Bytes('%PDF-1.7 agenda') });

const ADD = { eventId: 'ev-a', file: 'agenda.pdf' };
const BEFORE = { eventId: 'ev-a', file: 'agenda.pdf', size: '15', contentType: 'application/pdf' };
const SERVER_ERROR = { type: 'api_error', status: 503, message: 'Service unavailable.' } as const;

describe('add-calendar-draft-attachment between the plan and the write', () => {
  it('passes over an event that lost its prefix after the plan, and uploads nothing', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')]);
    calendar.hooks.afterRead = (count) => {
      if (count === 1) calendar.edit('ev-a', { subject: 'Budget review' });
    };
    const run = await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { files: disk() });
    expect(run['skipped']).toEqual([
      {
        target: '/me/events/ev-a/attachments',
        before: BEFORE,
        reason: 'The item changed after the plan, so this run passes over it. Run the command again to see it as it is now.',
      },
    ]);
    expect(calendar.calls.filter((call) => call.startsWith('UPLOAD'))).toEqual([]);
  });

  it('reports a read of the event that fails just before the upload, and uploads nothing', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')]);
    calendar.hooks.afterRead = (count) => {
      if (count === 1) calendar.failures.set('GET /me/events/ev-a', SERVER_ERROR);
    };
    const run = await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { files: disk() });
    expect(run['error']).toEqual({ source: 'graph', message: 'Service unavailable.' });
    expect(calendar.calls.filter((call) => call.startsWith('UPLOAD'))).toEqual([]);
  });

  it('finds the id of an attachment that the upload gave with no id, by its name among the new attachments', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')], { 'ev-a': [textAttachment('a0', 'agenda.pdf', 'old')] });
    calendar.uploadWithoutId = true;
    const run = await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { files: disk() });
    expect((run['changes'] as ReadonlyArray<{ after: unknown }>)[0]?.after).toEqual({ eventId: 'ev-a', attachmentId: 'ev-att-1' });
  });

  it('reports a failed upload, and records no change', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')]);
    calendar.failures.set('UPLOAD /me/events/ev-a/attachments', { type: 'api_error', status: 413, message: 'Too large.' });
    const journal = createRunJournalFake();
    expect((await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { journal, files: disk() }))['error']).toMatchObject({ message: 'Too large.' });
    expect(journal.records.size).toBe(0);
  });

  it('refuses an answer of the attachments that it cannot read, before any write', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')]);
    calendar.answers.set('GET /me/events/ev-a/attachments', { value: [{ id: 'a1' }] });
    expect((await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { files: disk() }))['error']).toMatchObject({
      message: expect.stringContaining('the attachments of a calendar draft'),
    });
    expect(calendar.calls.filter((call) => call.startsWith('UPLOAD'))).toEqual([]);
  });
});

describe('the undo of add-calendar-draft-attachment', () => {
  const added = async (): Promise<{ calendar: ReturnType<typeof createCalendarAttachmentsFake>; journal: ReturnType<typeof createRunJournalFake> }> => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')]);
    const journal = createRunJournalFake();
    await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { journal, files: disk() });
    return { calendar, journal };
  };

  it('keeps the attachment of an event that is no longer a calendar draft', async () => {
    for (const change of [{ subject: 'Budget review' }, { attendees: [{ emailAddress: { address: 'a@example.com' } }] }]) {
      const { calendar, journal } = await added();
      calendar.edit('ev-a', change);
      expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual([expect.stringMatching(/^changed: /)]);
      expect(calendar.files.get('ev-a')?.length).toBe(1);
    }
  });

  it('keeps an attachment that has another name now', async () => {
    const { calendar, journal } = await added();
    calendar.files.set('ev-a', [textAttachment('ev-att-1', 'renamed.pdf', 'x')]);
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual([expect.stringMatching(/^changed: /)]);
    expect(calendar.files.get('ev-a')?.length).toBe(1);
  });

  it('says missing for an attachment or an event that is gone', async () => {
    const { calendar, journal } = await added();
    calendar.files.set('ev-a', []);
    expect(statusesOf(await undoWrite(calendar.graph, journal, false))).toEqual([expect.stringMatching(/^missing: /)]);
    calendar.events.delete('ev-a');
    expect(statusesOf(await undoWrite(calendar.graph, journal, false))).toEqual([expect.stringMatching(/^missing: /)]);
  });
});
