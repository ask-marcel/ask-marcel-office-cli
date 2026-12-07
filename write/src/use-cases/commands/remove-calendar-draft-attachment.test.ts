import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { Event } from '../../test-helpers/calendar-store-fake.ts';
import { seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { createCalendarAttachmentsFake } from '../../test-helpers/calendar-attachments-fake.ts';
import type { StoredAttachment } from '../../test-helpers/draft-attachments-fake.ts';
import { textAttachment } from '../../test-helpers/draft-attachments-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';
import { commands } from './write-commands.ts';

/*
 * remove-calendar-draft-attachment: removes one file attachment of a calendar
 * draft. Before the delete, the run reads the bytes of the file, and the run
 * journal keeps them (at most 25 MB), so the undo attaches the file again,
 * with a new id. An attachment that the undo cannot make again (an attached
 * item, a link, a picture in the body, a file above 25 MB) is refused.
 */

const NOTES = textAttachment('a1', 'notes.txt', 'Meeting notes.', { contentType: 'text/plain' });
const REMOVE = { eventId: 'ev-a', attachmentId: 'a1' };
const BEFORE = { eventId: 'ev-a', attachmentId: 'a1', file: 'notes.txt', size: '184' };
const TARGET = '/me/events/ev-a/attachments/a1';

const withFiles = (files: ReadonlyArray<StoredAttachment> = [NOTES], seed: Event = seededDraft('ev-a')): ReturnType<typeof createCalendarAttachmentsFake> =>
  createCalendarAttachmentsFake([seed], { 'ev-a': files });

describe('remove-calendar-draft-attachment', () => {
  it('shows the attachment in a dry-run, removes it, and the undo attaches the file again with a new id', async () => {
    const calendar = withFiles();
    const dry = await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE, { dryRun: true });
    expect(dry).toEqual({ dryRun: true, command: 'remove-calendar-draft-attachment', changes: [{ action: 'remove-attachment', target: TARGET, before: BEFORE }] });
    expect(calendar.calls).toEqual(['GET /me/events/ev-a', `GET ${TARGET}`]);
    expect(calendar.paths.at(-1)).toBe(`${TARGET}?$select=id,name,size,contentType,isInline`);
    const journal = createRunJournalFake();
    const run = await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE, { journal });
    expect(run).toEqual({ done: 1, skipped: [], failed: [], runId: expect.any(String), changes: [{ action: 'remove-attachment', target: TARGET, before: BEFORE, after: {} }] });
    expect(calendar.calls.slice(-2)).toEqual([`GET ${TARGET}`, `DELETE ${TARGET}`]);
    expect(calendar.files.get('ev-a')).toEqual([]);
    const undone = await undoWrite(calendar.graph, journal, true);
    expect(undone).toMatchObject({ ok: true, value: { changes: [{ status: 'undone', now: { eventId: 'ev-a', attachmentId: 'ev-att-1' } }] } });
    expect(calendar.files.get('ev-a')).toEqual([{ ...NOTES, id: 'ev-att-1' }]);
  });

  it('reads the bytes that Graph gives wrapped in value, and attaches with no content type when Graph gives none', async () => {
    const calendar = withFiles();
    // The read of the bytes is the one GET of the attachment with no query.
    calendar.onCall = () => {
      if (calendar.paths.at(-1) === TARGET) calendar.answers.set(`GET ${TARGET}`, { value: { contentBytes: NOTES.contentBytes } });
    };
    const journal = createRunJournalFake();
    await runWrite(calendar.graph, 'remove-calendar-draft-attachment', REMOVE, { journal });
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual(['undone']);
    expect(calendar.files.get('ev-a')).toEqual([{ id: 'ev-att-1', name: 'notes.txt', contentBytes: NOTES.contentBytes }]);
  });
});

describe('the refusals of remove-calendar-draft-attachment', () => {
  const refusal = async (calendar: ReturnType<typeof createCalendarAttachmentsFake>, params: Record<string, string> = REMOVE): Promise<{ error: unknown; calls: string[] }> => {
    const result = await runWrite(calendar.graph, 'remove-calendar-draft-attachment', params);
    expect(calendar.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
    return { error: result['error'], calls: calendar.calls };
  };

  it('refuses an event that is not a calendar draft, after one read of the event', async () => {
    expect(await refusal(withFiles([NOTES], seededDraft('ev-a', { attendees: [{ emailAddress: { address: 'a@example.com' } }] })))).toEqual({
      error: expect.objectContaining({ code: 'calendar_draft_has_attendees' }),
      calls: ['GET /me/events/ev-a'],
    });
    expect((await refusal(withFiles([NOTES], seededDraft('ev-a', { singleValueExtendedProperties: [] })))).error).toMatchObject({ code: 'not_a_calendar_draft' });
  });

  it('refuses ids that are not Graph ids before any request', async () => {
    expect(await refusal(withFiles(), { eventId: 'ev-a', attachmentId: '../cancel' })).toEqual({
      error: expect.objectContaining({ code: 'invalid_id', message: expect.stringMatching(/^--attachment-id: /) }),
      calls: [],
    });
    expect(await refusal(withFiles(), { eventId: 'ev a', attachmentId: 'a1' })).toEqual({
      error: expect.objectContaining({ code: 'invalid_id', message: expect.stringMatching(/^--event-id: /) }),
      calls: [],
    });
  });

  it('refuses an attachment that the event does not have', async () => {
    expect((await refusal(withFiles([]))).error).toEqual({
      source: 'validation',
      code: 'calendar_attachment_not_found',
      message: '--attachment-id: the draft has no attachment with this id. list-calendar-event-attachments gives the id of each attachment of an event.',
    });
  });

  it('refuses an attached item, a link and a picture in the body, which the undo cannot make again', async () => {
    for (const type of ['#microsoft.graph.itemAttachment', '#microsoft.graph.referenceAttachment']) {
      expect((await refusal(withFiles([{ ...NOTES, type }]))).error).toMatchObject({ code: 'not_a_file_attachment' });
    }
    expect((await refusal(withFiles([{ ...NOTES, isInline: true }]))).error).toEqual({
      source: 'validation',
      code: 'inline_attachment',
      message: '--attachment-id: the attachment is a picture in the body of the event. The undo cannot put it back in the body, so this command does not remove it.',
    });
  });

  it('takes a file that the list gives as 25000000 bytes, and refuses one above it', async () => {
    const sized = (listed: number): StoredAttachment => ({ ...NOTES, contentBytes: Buffer.alloc(listed - 170).toString('base64') });
    expect((await refusal(withFiles([sized(25_000_001)]))).error).toMatchObject({ code: 'attachment_too_large_for_undo' });
    expect((await runWrite(withFiles([sized(25_000_000)]).graph, 'remove-calendar-draft-attachment', REMOVE, { dryRun: true }))['changes']).toEqual([
      { action: 'remove-attachment', target: TARGET, before: { ...BEFORE, size: '25000000' } },
    ]);
  });

  it('refuses an answer of the attachment that it cannot read', async () => {
    const calendar = withFiles();
    calendar.answers.set(`GET ${TARGET}`, { id: 'a1' });
    expect((await refusal(calendar)).error).toMatchObject({ message: expect.stringContaining('an attachment of a calendar draft') });
  });

  it('refuses for a library caller the same way', async () => {
    const calendar = withFiles([NOTES], seededDraft('ev-a', { subject: 'Budget review' }));
    expect(await commands['remove-calendar-draft-attachment']?.execute(calendar.graph, REMOVE)).toMatchObject({ ok: false, error: { code: 'calendar_draft_prefix_missing' } });
  });
});
