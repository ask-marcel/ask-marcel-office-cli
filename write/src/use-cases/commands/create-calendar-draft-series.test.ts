import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { CALENDAR_ZONE, createCalendarStoreFake } from '../../test-helpers/calendar-store-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * create-calendar-draft with --repeat makes a series of DRAFT events: the
 * series master has the prefix, the mark of this CLI and no attendees. The
 * series starts on the day of the start, in the time zone of the mailbox. A
 * monthly series repeats on the day of the start, and a yearly series on its
 * day and month. Each bad combination of the flags is refused before any write.
 */

const MEETING = {
  subject: 'Team sync',
  start: '2026-12-07T09:00',
  end: '2026-12-07T09:30',
};

type Sent = {
  readonly graph: WriteGraph;
  readonly bodies: Array<Record<string, unknown>>;
};

const sending = (calendar: ReturnType<typeof createCalendarStoreFake>): Sent => {
  const bodies: Array<Record<string, unknown>> = [];
  const graph = {
    ...calendar.graph,
    post: async (path: string, body: unknown) => (bodies.push(body as Record<string, unknown>), calendar.graph.post(path, body)),
  };
  return { graph, bodies };
};

const recurrenceOf = (sent: Sent, index: number): unknown => sent.bodies[index]?.['recurrence'];

describe('create-calendar-draft with --repeat', () => {
  it('creates a weekly series on the given days with an end date, in the time zone of the mailbox and with no attendees, and the undo deletes the series', async () => {
    const calendar = createCalendarStoreFake();
    const sent = sending(calendar);
    const journal = createRunJournalFake();
    const run = await runWrite(
      sent.graph,
      'create-calendar-draft',
      {
        ...MEETING,
        repeat: 'weekly',
        days: ' Monday,wednesday ',
        until: '2026-12-31',
      },
      { journal }
    );
    expect(run).toMatchObject({
      done: 1,
      skipped: [],
      failed: [],
      runId: RUN_ID,
    });
    expect(run['changes']).toMatchObject([
      {
        before: {
          subject: '[DRAFT] Team sync',
          start: '2026-12-07T09:00',
          end: '2026-12-07T09:30',
          timeZone: CALENDAR_ZONE,
          repeat: 'weekly',
        },
      },
    ]);
    expect(recurrenceOf(sent, 0)).toStrictEqual({
      pattern: {
        type: 'weekly',
        interval: 1,
        daysOfWeek: ['monday', 'wednesday'],
      },
      range: {
        type: 'endDate',
        startDate: '2026-12-07',
        endDate: '2026-12-31',
        recurrenceTimeZone: CALENDAR_ZONE,
      },
    });
    expect(JSON.stringify(sent.bodies).toLowerCase()).not.toContain('"attendees"');
    expect(calendar.events.get('event-1')).toMatchObject({
      type: 'seriesMaster',
      subject: '[DRAFT] Team sync',
      attendees: [],
    });
    expect(statusesOf(await undoWrite(calendar.graph, journal, true))).toEqual(['undone']);
    expect(calendar.calls.at(-1)).toBe('DELETE /me/events/event-1');
    expect(calendar.events.size).toBe(0);
  });

  it('creates a daily series with a count, and a series with no end', async () => {
    const calendar = createCalendarStoreFake();
    const sent = sending(calendar);
    await runWrite(sent.graph, 'create-calendar-draft', {
      ...MEETING,
      repeat: 'daily',
      interval: '2',
      count: '10',
    });
    await runWrite(sent.graph, 'create-calendar-draft', {
      ...MEETING,
      repeat: 'weekly',
      days: 'friday',
      interval: '99',
    });
    expect(recurrenceOf(sent, 0)).toStrictEqual({
      pattern: { type: 'daily', interval: 2 },
      range: {
        type: 'numbered',
        startDate: '2026-12-07',
        numberOfOccurrences: 10,
        recurrenceTimeZone: CALENDAR_ZONE,
      },
    });
    expect(recurrenceOf(sent, 1)).toStrictEqual({
      pattern: { type: 'weekly', interval: 99, daysOfWeek: ['friday'] },
      range: {
        type: 'noEnd',
        startDate: '2026-12-07',
        recurrenceTimeZone: CALENDAR_ZONE,
      },
    });
    expect([...calendar.events.values()].map((event) => event['type'])).toEqual(['seriesMaster', 'seriesMaster']);
  });

  it('creates a monthly series on the day of the start, and a yearly series on the day and the month of the start', async () => {
    const calendar = createCalendarStoreFake();
    const sent = sending(calendar);
    await runWrite(sent.graph, 'create-calendar-draft', {
      ...MEETING,
      repeat: 'monthly',
      count: '999',
    });
    await runWrite(sent.graph, 'create-calendar-draft', {
      ...MEETING,
      start: '2027-03-15',
      end: '2027-03-16',
      allDay: 'true',
      repeat: 'yearly',
      until: '2027-03-15',
    });
    expect(recurrenceOf(sent, 0)).toStrictEqual({
      pattern: { type: 'absoluteMonthly', interval: 1, dayOfMonth: 7 },
      range: {
        type: 'numbered',
        startDate: '2026-12-07',
        numberOfOccurrences: 999,
        recurrenceTimeZone: CALENDAR_ZONE,
      },
    });
    expect(recurrenceOf(sent, 1)).toStrictEqual({
      pattern: {
        type: 'absoluteYearly',
        interval: 1,
        dayOfMonth: 15,
        month: 3,
      },
      range: {
        type: 'endDate',
        startDate: '2027-03-15',
        endDate: '2027-03-15',
        recurrenceTimeZone: CALENDAR_ZONE,
      },
    });
  });
});

const REPEAT_MISSING = {
  source: 'validation',
  code: 'calendar_repeat_missing',
  message: '--interval, --days, --until and --count change a series: give --repeat with them, or use them on an event that is a series.',
};

const REFUSALS: ReadonlyArray<[string, Record<string, string>, Record<string, string>]> = [
  [
    'a weekly series with no --days',
    { repeat: 'weekly' },
    {
      source: 'validation',
      code: 'calendar_days_missing',
      message: '--repeat weekly needs --days: give the days of the week, for example "monday,wednesday".',
    },
  ],
  [
    '--days on a series that is not weekly',
    { repeat: 'daily', days: 'monday' },
    {
      source: 'validation',
      code: 'calendar_days_not_weekly',
      message: '--days is only for a weekly series (--repeat weekly).',
    },
  ],
  [
    'a day that is not a day of the week',
    { repeat: 'weekly', days: 'monday,funday' },
    {
      source: 'validation',
      code: 'calendar_day_unknown',
      message: '--days must be English names of days of the week, separated by commas, for example "monday,wednesday".',
    },
  ],
  [
    '--until with --count',
    { repeat: 'daily', until: '2026-12-31', count: '3' },
    {
      source: 'validation',
      code: 'calendar_until_and_count',
      message: '--until and --count are mutually exclusive: give the last day of the series or the number of its dates.',
    },
  ],
  [
    '--until before the start',
    { repeat: 'daily', until: '2026-12-06' },
    {
      source: 'validation',
      code: 'calendar_until_before_start',
      message: '--until must not be before the first day of the series.',
    },
  ],
  [
    '--until that is not a day of the calendar',
    { repeat: 'daily', until: '2026-02-30' },
    {
      source: 'validation',
      code: 'invalid_series_until',
      message: '--until must be a day of the calendar in the form YYYY-MM-DD, for example 2026-12-31.',
    },
  ],
  ['an interval of 0', { repeat: 'daily', interval: '0' }, { message: '--interval must be a whole number from 1 to 99' }],
  ['an interval of 100', { repeat: 'daily', interval: '100' }, { message: '--interval must be a whole number from 1 to 99' }],
  ['a count of 0', { repeat: 'daily', count: '0' }, { message: '--count must be a whole number from 1 to 999' }],
  ['a count of 1000', { repeat: 'daily', count: '1000' }, { message: '--count must be a whole number from 1 to 999' }],
  ['--interval with no --repeat', { interval: '2' }, REPEAT_MISSING],
  ['--days with no --repeat', { days: 'monday' }, REPEAT_MISSING],
  ['--until with no --repeat', { until: '2026-12-31' }, REPEAT_MISSING],
  ['--count with --repeat none', { repeat: 'none', count: '3' }, REPEAT_MISSING],
];

describe('create-calendar-draft refuses, before any write', () => {
  it.each(REFUSALS)('%s', async (_name, change, refusal) => {
    const calendar = createCalendarStoreFake();
    const run = await runWrite(calendar.graph, 'create-calendar-draft', {
      ...MEETING,
      ...change,
    });
    expect(run['error']).toMatchObject(refusal);
    expect(calendar.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
  });
});
