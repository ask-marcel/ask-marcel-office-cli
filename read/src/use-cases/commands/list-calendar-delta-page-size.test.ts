import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { paginationHintFor } from '@ask-marcel/office-core/use-cases/commands/docs-render.ts';
import * as events from './list-calendar-events-delta.ts';
import * as view from './list-calendar-view-delta.ts';

const SPAN = { startDateTime: '2026-04-01T00:00:00Z', endDateTime: '2026-05-01T00:00:00Z' };
const EVENTS_PATH = '/me/events/delta()';
const VIEW_PATH = '/me/calendarView/delta()?startDateTime=2026-04-01T00:00:00Z&endDateTime=2026-05-01T00:00:00Z';

type Sent = { readonly path: string; readonly headers: Readonly<Record<string, string>> | undefined };

const sentBy = async (execute: ReadCommand['execute'], params: Record<string, string>): Promise<ReadonlyArray<Sent>> => {
  const sent: Sent[] = [];
  const graph = fakeReadGraph({
    get: async (path, headers) => {
      sent.push({ path, headers });
      return ok({ value: [] });
    },
  });
  await execute(graph, params);
  return sent;
};

describe('the page size of a calendar delta', () => {
  it('goes to Graph as a Prefer header, never in the address, which Graph refuses', async () => {
    expect(await sentBy(events.execute, { top: '50' })).toEqual([{ path: EVENTS_PATH, headers: { Prefer: 'odata.maxpagesize=50' } }]);
    expect(await sentBy(view.execute, { ...SPAN, top: '20' })).toEqual([{ path: VIEW_PATH, headers: { Prefer: 'odata.maxpagesize=20' } }]);
  });

  it('with no --top, no header is sent and Graph picks the size', async () => {
    expect(await sentBy(events.execute, {})).toEqual([{ path: EVENTS_PATH, headers: {} }]);
    expect(await sentBy(view.execute, SPAN)).toEqual([{ path: VIEW_PATH, headers: {} }]);
  });

  it('is explained in the help of both: the address takes no $top, and --top becomes a header', () => {
    for (const command of [events, view]) expect(paginationHintFor(command.meta.paginationStrategy)).toContain('into a `Prefer: odata.maxpagesize=<N>` request header');
  });
});

describe('an error of the events delta with no text', () => {
  it('keeps its type and its status beside the hint', async () => {
    const graph = fakeReadGraph({ get: async () => err({ type: 'api_error', status: 500, message: 'UnknownError: ' }) });

    expect(await events.execute(graph, {})).toMatchObject({ ok: false, error: { type: 'api_error', status: 500 } });
  });

  it('gets no hint when it is no answer of Graph', async () => {
    const lost: GraphError = { type: 'network_error', message: 'UnknownError:' };

    expect(await events.execute(fakeReadGraph({ get: async () => err(lost) }), {})).toEqual(err(lost));
  });
});
