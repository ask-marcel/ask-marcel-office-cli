import { z } from 'zod';

/*
 * A series of calendar drafts and its Graph `recurrence`. This CLI makes four
 * patterns: daily, weekly on given days, monthly on the day of the start
 * (`absoluteMonthly`) and yearly on the day and the month of the start
 * (`absoluteYearly`). The series starts on `startDate`, a day in the time zone
 * of the recurrence. It ends on a day, after a count of dates, or never.
 */

/** How a series of this CLI repeats. */
export type Repeat = 'daily' | 'weekly' | 'monthly' | 'yearly';

/** The end of a series. */
export type SeriesEnd = { readonly kind: 'none' } | { readonly kind: 'until'; readonly day: string } | { readonly kind: 'count'; readonly count: number };

/** A series as this CLI makes it. `days` are the lower-case English days of a weekly series. */
export type Series = {
  readonly repeat: Repeat;
  readonly interval: number;
  readonly days: ReadonlyArray<string>;
  readonly startDate: string;
  readonly end: SeriesEnd;
};

export const NO_END: SeriesEnd = { kind: 'none' };

/** A series as a read of Graph gives it: the days of a series that is not weekly can be missing. */
export type ReadSeries = Omit<Series, 'days'> & { readonly days: ReadonlyArray<string> | undefined };

const GRAPH_TYPE = {
  daily: 'daily',
  weekly: 'weekly',
  monthly: 'absoluteMonthly',
  yearly: 'absoluteYearly',
} as const;

// The fields of each pattern that this CLI sets, from the days and from the start day `YYYY-MM-DD`.
const PATTERN_FIELDS: Readonly<Record<Repeat, (series: Series) => Record<string, unknown>>> = {
  daily: () => ({}),
  weekly: (series) => ({ daysOfWeek: [...series.days] }),
  monthly: (series) => ({ dayOfMonth: Number(series.startDate.slice(8, 10)) }),
  yearly: (series) => ({
    dayOfMonth: Number(series.startDate.slice(8, 10)),
    month: Number(series.startDate.slice(5, 7)),
  }),
};

const rangeEndOf = (end: SeriesEnd): Record<string, unknown> => {
  switch (end.kind) {
    case 'until':
      return { type: 'endDate', endDate: end.day };
    case 'count':
      return { type: 'numbered', numberOfOccurrences: end.count };
    case 'none':
      return { type: 'noEnd' };
  }
};

/** The Graph `recurrence` of the series, in the time zone `timeZone`. */
export const graphRecurrenceOf = (series: Series, timeZone: string): Record<string, unknown> => ({
  pattern: {
    type: GRAPH_TYPE[series.repeat],
    interval: series.interval,
    ...PATTERN_FIELDS[series.repeat](series),
  },
  range: {
    ...rangeEndOf(series.end),
    startDate: series.startDate,
    recurrenceTimeZone: timeZone,
  },
});

const REPEAT_OF = { daily: 'daily', weekly: 'weekly', absoluteMonthly: 'monthly', absoluteYearly: 'yearly' } as const;

const rangeSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('endDate'), startDate: z.string(), endDate: z.string() }).loose(),
  z.object({ type: z.literal('numbered'), startDate: z.string(), numberOfOccurrences: z.number() }).loose(),
  z.object({ type: z.literal('noEnd'), startDate: z.string() }).loose(),
]);

const recurrenceSchema = z.object({
  pattern: z.object({ type: z.enum(['daily', 'weekly', 'absoluteMonthly', 'absoluteYearly']), interval: z.number(), daysOfWeek: z.array(z.string()).optional() }).loose(),
  range: rangeSchema,
});

const endOfRange = (range: z.infer<typeof rangeSchema>): SeriesEnd => {
  if (range.type === 'endDate') return { kind: 'until', day: range.endDate };
  return range.type === 'numbered' ? { kind: 'count', count: range.numberOfOccurrences } : NO_END;
};

/** The series of a Graph `recurrence`; undefined for no recurrence, or for a pattern that this CLI does not make. */
export const seriesOf = (recurrence: unknown): ReadSeries | undefined => {
  const read = recurrenceSchema.safeParse(recurrence);
  if (!read.success) return undefined;
  const { pattern, range } = read.data;
  return { repeat: REPEAT_OF[pattern.type], interval: pattern.interval, days: pattern.daysOfWeek, startDate: range.startDate, end: endOfRange(range) };
};
