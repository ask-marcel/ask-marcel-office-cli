import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { CALENDAR_ZONE, createCalendarStoreFake, seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { runWrite, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * delete-calendar-draft on a series deletes the whole series. It reads the
 * series in the time zone of its recurrence, so the copy in the run journal
 * has a start on the first day of the series. The undo makes the series again
 * with the same pattern and range: it is a new series, so the changes of
 * single dates and the old Teams link are lost, and the undo says so.
 */

const WEEKLY = {
  pattern: { type: 'weekly', interval: 1, daysOfWeek: ['monday', 'wednesday'] },
  range: { type: 'endDate', startDate: '2026-12-07', endDate: '2026-12-31', recurrenceTimeZone: CALENDAR_ZONE },
};

describe('delete-calendar-draft on a series', () => {
  it('deletes a series, and the undo makes it again with the same pattern and range and reports that the changes of single dates and the old Teams link are lost', async () => {
    const start = { dateTime: '2026-12-07T09:00:00.0000000', timeZone: 'UTC' };
    const end = { dateTime: '2026-12-07T10:00:00.0000000', timeZone: 'UTC' };
    const calendar = createCalendarStoreFake([seededDraft('ev-s', { start, end, recurrence: WEEKLY })]);
    const recurrence = structuredClone(calendar.events.get('ev-s')?.['recurrence']);
    const bodies: Array<Record<string, unknown>> = [];
    const graph = { ...calendar.graph, post: async (path: string, body: unknown) => (bodies.push(body as Record<string, unknown>), calendar.graph.post(path, body)) };
    const journal = createRunJournalFake();
    const run = await runWrite(graph, 'delete-calendar-draft', { eventId: 'ev-s' }, { journal });
    expect(run).toMatchObject({ done: 1, failed: [], skipped: [], changes: [{ action: 'delete-calendar-draft', target: '/me/events/ev-s', after: {} }] });
    expect(calendar.events.has('ev-s')).toBe(false);
    expect(calendar.prefers.slice(0, 2)).toEqual(['outlook.body-content-type="text"', `outlook.timezone="${CALENDAR_ZONE}", outlook.body-content-type="text"`]);
    const undo = await undoWrite(graph, journal, true);
    expect(undo.ok && undo.value.changes.map((change) => [change.status, change.now])).toEqual([
      ['undone', { eventId: 'event-1', lost: 'the changes of single dates of the series, and the old Teams link of an online meeting' }],
    ]);
    expect(bodies[0]?.['recurrence']).toStrictEqual(recurrence);
    expect(calendar.events.get('event-1')).toMatchObject({ type: 'seriesMaster', recurrence, subject: '[DRAFT] Budget review', start, attendees: [] });
  });
});
