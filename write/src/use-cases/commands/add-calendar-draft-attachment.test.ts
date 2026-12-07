import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { LocalFileReader } from '@ask-marcel/office-core/use-cases/commands/read-local-file.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { Event } from '../../test-helpers/calendar-store-fake.ts';
import { seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { createCalendarAttachmentsFake } from '../../test-helpers/calendar-attachments-fake.ts';
import { textAttachment } from '../../test-helpers/draft-attachments-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * add-calendar-draft-attachment: attaches a local file to a calendar draft
 * that create-calendar-draft made. The plan reads the file and the event, and
 * refuses an event that is not a calendar draft before any write. The undo
 * removes the attachment, only while the event is a calendar draft and still
 * has it.
 */

const disk = (): ReturnType<typeof createLocalBytesFake> =>
  createLocalBytesFake({
    'agenda.pdf': utf8Bytes('%PDF-1.7 agenda'),
    'empty.txt': new Uint8Array(0),
  });

const ADD = { eventId: 'ev-a', file: 'agenda.pdf' };
const BEFORE = { eventId: 'ev-a', file: 'agenda.pdf', size: '15', contentType: 'application/pdf' };
const AGENDA = { id: 'ev-att-1', name: 'agenda.pdf', contentType: 'application/pdf', contentBytes: Buffer.from('%PDF-1.7 agenda').toString('base64') };

describe('add-calendar-draft-attachment', () => {
  it('shows the file in a dry-run, attaches it, and the undo removes it', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')]);
    const dry = await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { dryRun: true, files: disk() });
    expect(dry).toEqual({
      dryRun: true,
      command: 'add-calendar-draft-attachment',
      changes: [{ action: 'add-attachment', target: '/me/events/ev-a/attachments', before: BEFORE }],
    });
    expect(calendar.calls).toEqual(['GET /me/events/ev-a', 'GET /me/events/ev-a/attachments']);
    expect(calendar.paths.at(-1)).toBe('/me/events/ev-a/attachments?$select=id,name,size');
    const journal = createRunJournalFake();
    const run = await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { journal, files: disk() });
    expect(run).toEqual({
      done: 1,
      skipped: [],
      failed: [],
      runId: expect.any(String),
      changes: [{ action: 'add-attachment', target: '/me/events/ev-a/attachments', before: BEFORE, after: { eventId: 'ev-a', attachmentId: 'ev-att-1' } }],
    });
    expect(calendar.files.get('ev-a')).toEqual([AGENDA]);
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual(['undone']);
    expect(calendar.files.get('ev-a')).toEqual([]);
  });

  it('attaches a file to the master of a series, so that it is on each date', async () => {
    const recurrence = { pattern: { type: 'daily', interval: 1 }, range: { type: 'numbered', startDate: '2026-11-20', numberOfOccurrences: 3 } };
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-s', { recurrence })]);
    const run = await runWrite(calendar.graph, 'add-calendar-draft-attachment', { eventId: 'ev-s', file: 'agenda.pdf' }, { files: disk() });
    expect(run).toMatchObject({ done: 1, failed: [], skipped: [] });
    expect(calendar.files.get('ev-s')?.map((file) => file.name)).toEqual(['agenda.pdf']);
  });

  it('warns in the dry-run of a name that the event has already, and of files above 25 MB', async () => {
    const big = { ...textAttachment('a1', 'AGENDA.pdf', 'old'), contentBytes: Buffer.alloc(25_000_000).toString('base64') };
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')], { 'ev-a': [big] });
    const dry = await runWrite(calendar.graph, 'add-calendar-draft-attachment', ADD, { dryRun: true, files: disk() });
    expect((dry['changes'] as ReadonlyArray<{ before: unknown }>)[0]?.before).toEqual({
      ...BEFORE,
      warning:
        'The draft has an attachment with this name already. An invitation of the event will be 25000185 bytes with its attachments: many mail servers refuse a mail above 25000000 bytes.',
    });
  });
});

describe('the refusals of add-calendar-draft-attachment', () => {
  const refusal = async (seed: Event, params: Record<string, string> = ADD, files: LocalFileReader = disk()): Promise<{ error: unknown; calls: string[] }> => {
    const calendar = createCalendarAttachmentsFake([seed]);
    const result = await runWrite(calendar.graph, 'add-calendar-draft-attachment', params, { files });
    expect(calendar.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
    return { error: result['error'], calls: calendar.calls };
  };

  it('refuses an event that is not a calendar draft, after one read of the event', async () => {
    const cases: ReadonlyArray<readonly [Event, string]> = [
      [seededDraft('ev-a', { singleValueExtendedProperties: [] }), 'not_a_calendar_draft'],
      [seededDraft('ev-a', { attendees: [{ emailAddress: { address: 'a@example.com' } }] }), 'calendar_draft_has_attendees'],
      [seededDraft('ev-a', { isOrganizer: false }), 'not_calendar_organizer'],
      [seededDraft('ev-a', { type: 'occurrence', seriesMasterId: 'ev-s' }), 'calendar_series'],
      [seededDraft('ev-a', { subject: 'Budget review' }), 'calendar_draft_prefix_missing'],
    ];
    for (const [seed, code] of cases) {
      expect(await refusal(seed)).toEqual({ error: expect.objectContaining({ source: 'validation', code }), calls: ['GET /me/events/ev-a'] });
    }
  });

  it('refuses an id that is not a Graph id, a missing file and an empty file before any request', async () => {
    expect(await refusal(seededDraft('ev-a'), { eventId: 'ev-a/cancel', file: 'agenda.pdf' })).toEqual({
      error: expect.objectContaining({ code: 'invalid_id', message: expect.stringMatching(/^--event-id: /) }),
      calls: [],
    });
    expect(await refusal(seededDraft('ev-a'), { eventId: 'ev-a', file: 'nothing.pdf' })).toEqual({ error: expect.objectContaining({ code: 'local_file_not_found' }), calls: [] });
    expect(await refusal(seededDraft('ev-a'), { eventId: 'ev-a', file: 'empty.txt' })).toEqual({
      error: { source: 'validation', code: 'attachment_file_empty', message: 'empty.txt is empty. Graph does not attach an empty file.' },
      calls: [],
    });
  });

  it('takes a file of 150000000 bytes and refuses a file of 150000001 bytes', async () => {
    const sized = (size: number): LocalFileReader => ({ stat: async () => ok({ kind: 'file', size }), readBytes: async () => ok(utf8Bytes('x')) });
    expect((await refusal(seededDraft('ev-a'), ADD, sized(150_000_001))).error).toMatchObject({
      code: 'local_file_too_large',
      message: 'agenda.pdf is 150000001 bytes, above the limit of 150000000 bytes for this upload.',
    });
    expect((await runWrite(createCalendarAttachmentsFake([seededDraft('ev-a')]).graph, 'add-calendar-draft-attachment', ADD, { files: sized(150_000_000) }))['done']).toBe(1);
  });

  it('refuses an event that is not there', async () => {
    expect((await refusal(seededDraft('ev-b'))).error).toMatchObject({ source: 'graph', message: expect.stringContaining('not found') });
  });
});
