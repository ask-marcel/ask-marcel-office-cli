import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { execute } from './list-calendar-event-instances.ts';

const EVENT = { eventId: 'e1', startDateTime: '2026-04-01T00:00:00Z', endDateTime: '2026-05-01T00:00:00Z' };
const REST = 'events/e1/instances?startDateTime=2026-04-01T00:00:00Z&endDateTime=2026-05-01T00:00:00Z';

const pathFor = async (params: Record<string, string>): Promise<string> => {
  const paths: string[] = [];
  const graph = fakeReadGraph({
    get: async (path) => {
      paths.push(path);
      return ok({ value: [] });
    },
  });
  await execute(graph, { ...EVENT, ...params });
  return paths.join(' ');
};

const answerTo = async (error: GraphError): Promise<unknown> => execute(fakeReadGraph({ get: async () => err(error) }), EVENT);

describe('the calendar whose series is read', () => {
  it('is the own default calendar with no --calendar-id, and with primary or default in any case', async () => {
    expect(await pathFor({})).toBe(`/me/calendar/${REST}`);
    for (const calendarId of ['primary', 'default', 'Default', 'PRIMARY']) expect([calendarId, await pathFor({ calendarId })]).toEqual([calendarId, `/me/calendar/${REST}`]);
  });

  it('is the named calendar for each other id', async () => {
    expect(await pathFor({ calendarId: 'AAMk-team' })).toBe(`/me/calendars/AAMk-team/${REST}`);
  });
});

describe('an error of Graph for a series', () => {
  const NOT_A_SERIES = 'ErrorInvalidRequest: ExpandSeries can only be performed against a series.';

  it('says that the event does not repeat, with a code that a program can read', async () => {
    expect(await answerTo({ type: 'api_error', status: 400, message: NOT_A_SERIES })).toMatchObject({
      ok: false,
      error: { type: 'api_error', status: 400, code: 'cli_rewrite_expand_series_not_recurring', message: expect.stringContaining('not a recurring series') },
    });
  });

  it('stays as it is when Graph says something else, or when it is no answer of Graph', async () => {
    const others: ReadonlyArray<GraphError> = [
      { type: 'api_error', status: 404, message: 'ErrorItemNotFound: the event is gone' },
      { type: 'network_error', message: NOT_A_SERIES },
    ];
    for (const other of others) expect(await answerTo(other)).toEqual(err(other));
  });
});
