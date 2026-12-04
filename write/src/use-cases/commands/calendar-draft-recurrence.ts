import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { CommandOptionMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { ReadSeries, Repeat, Series, SeriesEnd } from '../../domain/calendar-draft-series.ts';
import { graphRecurrenceOf, NO_END } from '../../domain/calendar-draft-series.ts';
import { isDay } from '../../domain/todo-fields.ts';

/*
 * The recurrence flags of a calendar draft: --repeat, --interval, --days,
 * --until and --count. On an event that is a series, the flags change only
 * what they give: Graph replaces the whole `recurrence` on a write, so the
 * merge with the series of before is here. A new start moves the first day of
 * the series. `--repeat none` makes a series a single event.
 */

export const REPEATS = ['daily', 'weekly', 'monthly', 'yearly', 'none'] as const;

const DAYS: ReadonlySet<string> = new Set(['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']);

/** The schema of the recurrence options; each is optional. */
export const recurrenceShape = {
  repeat: z.enum(REPEATS).optional(),
  interval: z
    .string()
    .refine((value) => /^[1-9]\d?$/.test(value), 'must be a whole number from 1 to 99')
    .optional(),
  days: z.string().optional(),
  until: z.string().optional(),
  count: z
    .string()
    .refine((value) => /^[1-9]\d{0,2}$/.test(value), 'must be a whole number from 1 to 999')
    .optional(),
};

export type RecurrenceParams = z.infer<z.ZodObject<typeof recurrenceShape>>;

/** The first day of the series: the day of the start, and whether the run gives a new start. */
export type SeriesStart = { readonly day: string; readonly moved: boolean };

const refused = (code: string, message: string): Result<never, GraphError> => err({ type: 'validation_error', code, message });

const hasSeriesFlag = (params: RecurrenceParams): boolean => params.interval !== undefined || params.days !== undefined || params.until !== undefined || params.count !== undefined;

// A flag that does not go with the others or with the repeat, before the merge.
const flagRefusal = (params: RecurrenceParams, repeat: Repeat): Result<never, GraphError> | undefined => {
  if (params.until !== undefined && params.count !== undefined)
    return refused('calendar_until_and_count', '--until and --count are mutually exclusive: give the last day of the series or the number of its dates.');
  if (params.days !== undefined && repeat !== 'weekly') return refused('calendar_days_not_weekly', '--days is only for a weekly series (--repeat weekly).');
  if (params.until !== undefined && !isDay(params.until))
    return refused('invalid_series_until', '--until must be a day of the calendar in the form YYYY-MM-DD, for example 2026-12-31.');
  return undefined;
};

const daysFor = (params: RecurrenceParams, repeat: Repeat, current: ReadSeries | undefined): Result<ReadonlyArray<string>, GraphError> => {
  const days = params.days === undefined ? (current?.days ?? []) : params.days.split(',').map((day) => day.trim().toLowerCase());
  if (!days.every((day) => DAYS.has(day)))
    return refused('calendar_day_unknown', '--days must be English names of days of the week, separated by commas, for example "monday,wednesday".');
  if (repeat === 'weekly' && days.length === 0) return refused('calendar_days_missing', '--repeat weekly needs --days: give the days of the week, for example "monday,wednesday".');
  return ok(days);
};

const endOf = (params: RecurrenceParams, current: ReadSeries | undefined): SeriesEnd => {
  if (params.until !== undefined) return { kind: 'until', day: params.until };
  return params.count === undefined ? (current?.end ?? NO_END) : { kind: 'count', count: Number(params.count) };
};

// The series of the flags, merged with the series of before.
const seriesFrom = (params: RecurrenceParams, repeat: Repeat, current: ReadSeries | undefined, start: SeriesStart): Result<Series, GraphError> => {
  const refusal = flagRefusal(params, repeat);
  if (refusal !== undefined) return refusal;
  const days = daysFor(params, repeat, current);
  if (!days.ok) return days;
  const interval = params.interval === undefined ? (current?.interval ?? 1) : Number(params.interval);
  const startDate = start.moved || current === undefined ? start.day : current.startDate;
  const end = endOf(params, current);
  if (end.kind === 'until' && end.day < startDate) return refused('calendar_until_before_start', '--until must not be before the first day of the series.');
  return ok({ repeat, interval, days: days.value, startDate, end });
};

const singleField = (params: RecurrenceParams, current: ReadSeries | undefined): Result<Record<string, unknown>, GraphError> => {
  if (hasSeriesFlag(params))
    return refused('calendar_repeat_missing', '--interval, --days, --until and --count change a series: give --repeat with them, or use them on an event that is a series.');
  return ok(current === undefined ? {} : { recurrence: null });
};

/**
 * The `recurrence` field that the flags give, in the time zone `timeZone`:
 * none when they change nothing, `null` to make a series a single event.
 * `current` is the series of the event, or undefined for a single event or a create.
 */
export const recurrenceFieldOf = (params: RecurrenceParams, current: ReadSeries | undefined, start: SeriesStart, timeZone: string): Result<Record<string, unknown>, GraphError> => {
  const repeat = params.repeat ?? current?.repeat;
  if (repeat === undefined || repeat === 'none') return singleField(params, current);
  if (params.repeat === undefined && !hasSeriesFlag(params) && !start.moved) return ok({});
  const series = seriesFrom(params, repeat, current, start);
  return series.ok ? ok({ recurrence: graphRecurrenceOf(series.value, timeZone) }) : series;
};

const option = (name: string, description: string, argumentHint?: CommandOptionMeta['argumentHint']): CommandOptionMeta => ({
  name,
  key: name,
  required: false,
  description,
  ...(argumentHint === undefined ? {} : { argumentHint }),
});

/** The recurrence options, as the docs show them. */
export const RECURRENCE_OPTIONS: ReadonlyArray<CommandOptionMeta> = [
  option(
    'repeat',
    'How the event repeats: `daily`, `weekly` (on the days of --days), `monthly` (on the day of the month of the start), `yearly` (on the day and the month of the start), or `none` for a single event. On a series, a change changes all its dates, and `none` makes it a single event.',
    { kind: 'magicValue', values: REPEATS }
  ),
  option('interval', 'The number of days, weeks, months or years from one date of the series to the next, from 1 to 99. The default is 1.'),
  option(
    'days',
    'The days of the week of a weekly series, separated by commas, for example "monday,wednesday". A weekly series must have them, and only a weekly series can have them.'
  ),
  option(
    'until',
    'The last day of the series: YYYY-MM-DD in the time zone of the mailbox. It must not be before the first day of the series. Not with --count. With no --until and no --count, the series has no end.',
    { kind: 'iso8601' }
  ),
  option('count', 'The number of dates of the series, from 1 to 999. Not with --until.'),
];

/** The `recurrence` part of the body templates. */
export const RECURRENCE_TEMPLATE =
  "recurrence?: { pattern: { type: 'daily', 'weekly', 'absoluteMonthly' or 'absoluteYearly' (from {repeat}), interval: {interval}, daysOfWeek?: [{days}], dayOfMonth?: <the day of the start>, month?: <the month of the start> }, range: { type: 'endDate', 'numbered' or 'noEnd', startDate: <the day of the start>, endDate?: '{until}', numberOfOccurrences?: {count}, recurrenceTimeZone: <time zone of the mailbox> } }";
