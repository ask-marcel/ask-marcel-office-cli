import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { CALENDAR_ZONE, createCalendarStoreFake, seededDraft } from '../../test-helpers/calendar-store-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * update-calendar-draft on a series changes only the recurrence flags that
 * the run gives: Graph replaces the whole recurrence on a write, so the
 * command merges the flags with the series of before. A new start moves the
 * first day of the series. --repeat makes a single draft a series, and
 * `--repeat none` makes a series a single event. The undo writes the
 * recurrence of before back.
 */

type Calendar = ReturnType<typeof createCalendarStoreFake>;

type Patched = { readonly graph: WriteGraph; readonly bodies: Array<Record<string, unknown>> };

const patching = (calendar: Calendar): Patched => {
  const bodies: Array<Record<string, unknown>> = [];
  const graph = { ...calendar.graph, patch: async (path: string, body: unknown) => (bodies.push(body as Record<string, unknown>), calendar.graph.patch(path, body)) };
  return { graph, bodies };
};

const WEEKLY = {
  pattern: { type: 'weekly', interval: 1, daysOfWeek: ['monday', 'wednesday'] },
  range: { type: 'endDate', startDate: '2026-12-07', endDate: '2026-12-31', recurrenceTimeZone: CALENDAR_ZONE },
};

const MONTHLY = {
  pattern: { type: 'absoluteMonthly', interval: 2, dayOfMonth: 7 },
  range: { type: 'numbered', startDate: '2026-12-07', numberOfOccurrences: 6, recurrenceTimeZone: CALENDAR_ZONE },
};

const series = (recurrence: Record<string, unknown>): Calendar =>
  createCalendarStoreFake([
    seededDraft('ev-s', {
      start: { dateTime: '2026-12-07T09:00:00.0000000', timeZone: 'UTC' },
      end: { dateTime: '2026-12-07T10:00:00.0000000', timeZone: 'UTC' },
      recurrence,
    }),
    seededDraft('ev-a'),
  ]);

const recurrenceOf = (calendar: Calendar, id: string): unknown => structuredClone(calendar.events.get(id)?.['recurrence']);

describe('update-calendar-draft on a series', () => {
  it('changes only the end date of a series and keeps its pattern and its days, and the undo writes the recurrence of before back', async () => {
    const calendar = series(WEEKLY);
    const sent = patching(calendar);
    const journal = createRunJournalFake();
    const before = recurrenceOf(calendar, 'ev-s');
    const run = await runWrite(sent.graph, 'update-calendar-draft', { eventId: 'ev-s', until: '2027-01-31' }, { journal });
    expect(run).toMatchObject({ done: 1, changes: [{ after: { fields: 'recurrence' } }] });
    expect(sent.bodies).toStrictEqual([
      {
        recurrence: {
          pattern: { type: 'weekly', interval: 1, daysOfWeek: ['monday', 'wednesday'] },
          range: { type: 'endDate', startDate: '2026-12-07', endDate: '2027-01-31', recurrenceTimeZone: CALENDAR_ZONE },
        },
      },
    ]);
    expect(statusesOf(await undoWrite(sent.graph, journal, true))).toEqual(['undone']);
    expect(sent.bodies[1]).toStrictEqual({ recurrence: before });
    expect(recurrenceOf(calendar, 'ev-s')).toEqual(before);
  });

  it('moves the start of a series, and the series starts on the new day', async () => {
    const calendar = series(MONTHLY);
    const sent = patching(calendar);
    await runWrite(sent.graph, 'update-calendar-draft', { eventId: 'ev-s', start: '2026-12-09T09:00', end: '2026-12-09T10:00' });
    expect(sent.bodies).toStrictEqual([
      {
        start: { dateTime: '2026-12-09T09:00:00', timeZone: CALENDAR_ZONE },
        end: { dateTime: '2026-12-09T10:00:00', timeZone: CALENDAR_ZONE },
        recurrence: {
          pattern: { type: 'absoluteMonthly', interval: 2, dayOfMonth: 9 },
          range: { type: 'numbered', startDate: '2026-12-09', numberOfOccurrences: 6, recurrenceTimeZone: CALENDAR_ZONE },
        },
      },
    ]);
    expect(calendar.events.get('ev-s')?.['type']).toBe('seriesMaster');
  });

  it('makes a single draft a series with --repeat, and a series a single event with --repeat none, and the undo restores each', async () => {
    const calendar = series(WEEKLY);
    const sent = patching(calendar);
    const journal = createRunJournalFake();
    const weekly = recurrenceOf(calendar, 'ev-s');
    await runWrite(sent.graph, 'update-calendar-draft', { eventId: 'ev-a', repeat: 'daily', count: '5' }, { journal });
    expect(sent.bodies).toStrictEqual([
      { recurrence: { pattern: { type: 'daily', interval: 1 }, range: { type: 'numbered', startDate: '2026-11-20', numberOfOccurrences: 5, recurrenceTimeZone: CALENDAR_ZONE } } },
    ]);
    expect(calendar.events.get('ev-a')?.['type']).toBe('seriesMaster');
    expect(statusesOf(await undoWrite(sent.graph, journal, true))).toEqual(['undone']);
    expect(calendar.events.get('ev-a')).toMatchObject({ type: 'singleInstance', recurrence: null });
    const second = createRunJournalFake();
    await runWrite(sent.graph, 'update-calendar-draft', { eventId: 'ev-s', repeat: 'none' }, { journal: second });
    expect(sent.bodies.at(-1)).toStrictEqual({ recurrence: null });
    expect(calendar.events.get('ev-s')).toMatchObject({ type: 'singleInstance', recurrence: null });
    expect(statusesOf(await undoWrite(sent.graph, second, true))).toEqual(['undone']);
    expect(calendar.events.get('ev-s')).toMatchObject({ type: 'seriesMaster', recurrence: weekly });
  });

  it('refuses a recurrence flag other than --repeat on an event that is not a series, before any write', async () => {
    const calendar = series(WEEKLY);
    const flags: ReadonlyArray<Record<string, string>> = [{ interval: '2' }, { days: 'monday' }, { until: '2026-12-31' }, { count: '3' }];
    for (const flag of flags) {
      expect((await runWrite(calendar.graph, 'update-calendar-draft', { eventId: 'ev-a', ...flag }))['error']).toMatchObject({
        source: 'validation',
        code: 'calendar_repeat_missing',
        message: '--interval, --days, --until and --count change a series: give --repeat with them, or use them on an event that is a series.',
      });
    }
    expect(calendar.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
  });
});

const range = (fields: Record<string, unknown>): Record<string, unknown> => ({ ...fields, startDate: '2026-12-07', recurrenceTimeZone: CALENDAR_ZONE });

const KEPT_ENDS: ReadonlyArray<[string, Record<string, unknown>, Record<string, unknown>]> = [
  [
    'an end day',
    { pattern: WEEKLY.pattern, range: range({ type: 'endDate', endDate: '2026-12-31' }) },
    { pattern: { type: 'weekly', interval: 3, daysOfWeek: ['monday', 'wednesday'] }, range: range({ type: 'endDate', endDate: '2026-12-31' }) },
  ],
  [
    'a count',
    { pattern: { type: 'absoluteYearly', interval: 1, dayOfMonth: 7, month: 12 }, range: range({ type: 'numbered', numberOfOccurrences: 4 }) },
    { pattern: { type: 'absoluteYearly', interval: 3, dayOfMonth: 7, month: 12 }, range: range({ type: 'numbered', numberOfOccurrences: 4 }) },
  ],
  ['no end', { pattern: { type: 'daily', interval: 1 }, range: range({ type: 'noEnd' }) }, { pattern: { type: 'daily', interval: 3 }, range: range({ type: 'noEnd' }) }],
];

describe('an update that changes only --interval', () => {
  it.each(KEPT_ENDS)('keeps the end of the series: %s', async (_name, recurrence, sent) => {
    const calendar = series(recurrence);
    const patched = patching(calendar);
    expect(await runWrite(patched.graph, 'update-calendar-draft', { eventId: 'ev-s', interval: '3' })).toMatchObject({ done: 1 });
    expect(patched.bodies).toStrictEqual([{ recurrence: sent }]);
  });
});

describe('an update of a series that does not give --repeat', () => {
  it('keeps a daily series daily with no days, and a weekly series with its days', async () => {
    const daily = series({ pattern: { type: 'daily', interval: 2 }, range: range({ type: 'noEnd' }) });
    const dailySent = patching(daily);
    await runWrite(dailySent.graph, 'update-calendar-draft', { eventId: 'ev-s', count: '5' });
    expect(dailySent.bodies).toStrictEqual([{ recurrence: { pattern: { type: 'daily', interval: 2 }, range: range({ type: 'numbered', numberOfOccurrences: 5 }) } }]);
    const weekly = series(WEEKLY);
    const weeklySent = patching(weekly);
    await runWrite(weeklySent.graph, 'update-calendar-draft', { eventId: 'ev-s', count: '5' });
    expect(weeklySent.bodies).toStrictEqual([
      { recurrence: { pattern: { type: 'weekly', interval: 1, daysOfWeek: ['monday', 'wednesday'] }, range: range({ type: 'numbered', numberOfOccurrences: 5 }) } },
    ]);
  });
});

describe('an update of a series with a pattern that this CLI does not make', () => {
  it('is refused before any write', async () => {
    const calendar = series({ pattern: { type: 'relativeMonthly', interval: 1, daysOfWeek: ['tuesday'], index: 'second' }, range: range({ type: 'noEnd' }) });
    const flags: ReadonlyArray<Record<string, string>> = [{ subject: 'Moved' }, { until: '2027-06-30' }, { repeat: 'monthly' }];
    for (const flag of flags) {
      expect((await runWrite(calendar.graph, 'update-calendar-draft', { eventId: 'ev-s', ...flag }))['error']).toMatchObject({
        source: 'validation',
        code: 'calendar_series_pattern_unknown',
        message: '--event-id: the series repeats in a way that this CLI does not make. Change it in Outlook.',
      });
    }
    expect(calendar.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
  });
});
