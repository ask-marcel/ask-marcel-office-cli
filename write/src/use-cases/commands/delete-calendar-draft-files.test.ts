import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { createCalendarAttachmentsFake } from '../../test-helpers/calendar-attachments-fake.ts';
import { textAttachment } from '../../test-helpers/draft-attachments-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * delete-calendar-draft on an event with files: the delete runs, but the copy
 * in the run journal has no files, so the plan warns that the undo makes the
 * event again without them.
 */

const BEFORE = { eventId: 'ev-a', subject: '[DRAFT] Budget review', start: '2026-11-20T14:00:00.0000000', end: '2026-11-20T15:00:00.0000000' };
const WARNING = 'The event has files. The undo makes the event again without its files: they are lost.';

describe('delete-calendar-draft on an event with files', () => {
  it('warns in the dry-run and in the run that the undo does not bring the files back, and the undo makes the event with no files', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')], { 'ev-a': [textAttachment('a1', 'notes.txt', 'Meeting notes.')] });
    const dry = await runWrite(calendar.graph, 'delete-calendar-draft', { eventId: 'ev-a' }, { dryRun: true });
    expect(dry['changes']).toEqual([{ action: 'delete-calendar-draft', target: '/me/events/ev-a', before: { ...BEFORE, warning: WARNING } }]);
    const journal = createRunJournalFake();
    const run = await runWrite(calendar.graph, 'delete-calendar-draft', { eventId: 'ev-a' }, { journal });
    expect(run).toMatchObject({ done: 1, changes: [{ before: { ...BEFORE, warning: WARNING }, after: {} }] });
    expect([calendar.events.has('ev-a'), calendar.files.has('ev-a')]).toEqual([false, false]);
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual(['undone']);
    expect(calendar.files.get('event-1') ?? []).toEqual([]);
  });

  it('gives no warning for an event with no files', async () => {
    const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')], { 'ev-a': [] });
    const dry = await runWrite(calendar.graph, 'delete-calendar-draft', { eventId: 'ev-a' }, { dryRun: true });
    expect(dry['changes']).toEqual([{ action: 'delete-calendar-draft', target: '/me/events/ev-a', before: BEFORE }]);
  });
});
