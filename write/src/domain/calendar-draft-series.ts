/*
 * A series of calendar drafts and its Graph `recurrence`. This CLI makes four
 * patterns: daily, weekly on given days, monthly on the day of the start
 * (`absoluteMonthly`) and yearly on the day and the month of the start
 * (`absoluteYearly`). The series starts on `startDate`, a day in the time zone
 * of the recurrence, and ends on a day, after a count of dates, or never.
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
  if (end.kind === 'until') return { type: 'endDate', endDate: end.day };
  return end.kind === 'count' ? { type: 'numbered', numberOfOccurrences: end.count } : { type: 'noEnd' };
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
