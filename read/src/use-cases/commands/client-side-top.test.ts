import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphClient, GraphError } from '../../infra/graph-client.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import * as listIncompletePlannerTasks from './list-incomplete-planner-tasks.ts';
import * as listMailAttachments from './list-mail-attachments.ts';
import * as listPlannerTasks from './list-planner-tasks.ts';

/*
 * QA 2026-11-26, R-1: Graph ignores `$top` on the Planner task list of the
 * user and on the attachments of a message (`--top 1` gave 21, 21 and 3
 * items). The CLI keeps the first `--top` items and says so in a `note`.
 */

const items = (count: number): ReadonlyArray<{ readonly id: string }> => Array.from({ length: count }, (_, index) => ({ id: `item-${index + 1}` }));

// Graph as it is on these paths: it answers `count` items for any `$top`. `paths` records each request.
const graphThatIgnoresTop = (count: number, paths: Array<string> = [], extra: Record<string, unknown> = {}): GraphClient =>
  fakeGraphClient({
    get: async (path: string) => {
      paths.push(decodeURIComponent(path));
      return ok({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#Collection', ...extra, value: items(count) });
    },
  });

const noteFor = (returned: number, kept: number): string =>
  `Graph ignores \`$top\` on this path: it returned ${returned} items, and the CLI kept the first ${kept} (a client-side cut). Give no \`--top\` to get the ${returned} items. A next page, if there is one, starts after item ${returned}.`;

type Listed = { readonly name: string; readonly command: Pick<ReadCommand, 'execute' | 'meta'>; readonly params: Record<string, string>; readonly path: string };

const COMMANDS: Array<Listed> = [
  { name: 'list-planner-tasks', command: listPlannerTasks, params: {}, path: '/me/planner/tasks?$top=1' },
  { name: 'list-incomplete-planner-tasks', command: listIncompletePlannerTasks, params: {}, path: '/me/planner/tasks?$filter=percentComplete ne 100&$top=1' },
  {
    name: 'list-mail-attachments',
    command: listMailAttachments,
    params: { messageId: 'm1' },
    path: '/me/messages/m1/attachments?$top=1&$select=id,name,contentType,size,isInline',
  },
];

describe.each(COMMANDS)('$name when Graph ignores $top', ({ command, params, path }) => {
  it('keeps the first item with --top 1, and the note gives the number of items that Graph returned', async () => {
    const paths: Array<string> = [];
    const result = await command.execute(graphThatIgnoresTop(21, paths), { ...params, top: '1' });
    expect(result).toEqual(ok({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#Collection', value: [{ id: 'item-1' }], note: noteFor(21, 1) }));
    expect(paths).toEqual([path]);
  });

  it('keeps the first 5 of 21 items with --top 5, in the order of Graph', async () => {
    const result = await command.execute(graphThatIgnoresTop(21), { ...params, top: '5' });
    expect(result.ok && (result.value as { value: ReadonlyArray<{ id: string }> }).value.map((item) => item.id)).toEqual(['item-1', 'item-2', 'item-3', 'item-4', 'item-5']);
    expect(result.ok && (result.value as { note?: string }).note).toBe(noteFor(21, 5));
  });

  it('changes nothing with no --top', async () => {
    const result = await command.execute(graphThatIgnoresTop(21), { ...params });
    expect(result).toEqual(ok({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#Collection', value: items(21) }));
  });

  it('changes nothing when Graph returns exactly --top items, or fewer', async () => {
    const exact = await command.execute(graphThatIgnoresTop(3), { ...params, top: '3' });
    expect(exact).toEqual(ok({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#Collection', value: items(3) }));
    const fewer = await command.execute(graphThatIgnoresTop(3), { ...params, top: '50' });
    expect(fewer).toEqual(ok({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#Collection', value: items(3) }));
  });

  it('keeps the other fields of the answer, such as the link to the next page', async () => {
    const next = { '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next?$skiptoken=abc' };
    const result = await command.execute(graphThatIgnoresTop(4, [], next), { ...params, top: '2' });
    expect(result).toEqual(
      ok({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#Collection', ...next, value: [{ id: 'item-1' }, { id: 'item-2' }], note: noteFor(4, 2) })
    );
  });

  it('gives the error of Graph as it is', async () => {
    const refused: GraphError = { type: 'api_error', status: 403, message: 'Forbidden' };
    const graph = fakeGraphClient({ get: async () => err(refused) });
    expect(await command.execute(graph, { ...params, top: '1' })).toEqual(err(refused));
  });

  it('gives an answer with no list as it is', async () => {
    const graph = fakeGraphClient({ get: async () => ok({ value: 'not a list' }) });
    expect(await command.execute(graph, { ...params, top: '1' })).toEqual(ok({ value: 'not a list' }));
    const empty = fakeGraphClient({ get: async () => ok(null) });
    expect(await command.execute(empty, { ...params, top: '1' })).toEqual(ok(null));
  });

  it('refuses a --top that is not a positive whole number before a Graph call', async () => {
    const paths: Array<string> = [];
    const result = await command.execute(graphThatIgnoresTop(21, paths), { ...params, top: 'two' });
    expect(result.ok).toBe(false);
    expect(!result.ok && result.error.type).toBe('validation_error');
    expect(paths).toEqual([]);
  });

  it('says in its docs that Graph ignores $top and that the CLI cuts the list', () => {
    expect(command.meta.summary).toContain('Graph ignores `$top` on this path: with `--top N` the CLI keeps the first N items and adds a `note`');
    expect(command.meta.responseShape).toContain('`note`');
  });
});
