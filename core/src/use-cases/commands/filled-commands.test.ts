import { describe, expect, it } from 'bun:test';
import { z } from 'zod';
import { err, ok } from '../../domain/result.ts';
import type { NameSource } from './bin-names.ts';
import type { Command, CommandMeta } from './command-types.ts';
import { withFilledNames } from './filled-commands.ts';

// The registry that a library entry exports: a program reads the texts of a
// command with no shell between them, so the registry fills the bin
// placeholders itself. The cases use a graph that is only a label.

type Graph = { readonly label: string };

const NAMES: NameSource = { binName: 'office-here', bins: { auth: 'office-auth', read: 'office-read', write: 'office-write' } };
const RAW = 'Run `{bin} docs`, `{auth-bin} login`, `{read-bin} list-drives` or `{write-bin} undo`.';
const FILLED = 'Run `office-here docs`, `office-auth login`, `office-read list-drives` or `office-write undo`.';

const META: CommandMeta = {
  summary: `Summary. ${RAW}`,
  category: 'mail',
  graphMethod: 'GET',
  graphPathTemplate: '/users/{id}/messages',
  graphDocsUrl: 'https://learn.microsoft.com/graph',
  options: [{ name: 'message-id', key: 'messageId', required: true, description: 'From `{read-bin} list-mail-messages`.' }],
  example: '{read-bin} get-widget --message-id m1',
  scopesRequired: ['Mail.Read'],
  effect: 'read',
};

const command = (parts: Partial<Command<Graph>>): Command<Graph> => ({ schema: z.object({}), meta: META, execute: async () => ok({}), ...parts });

const only = (parts: Partial<Command<Graph>>): Command<Graph> => {
  const filled = withFilledNames({ widget: command(parts) }, NAMES)['widget'];
  if (filled === undefined) throw new Error('the registry lost its command');
  return filled;
};

const GRAPH: Graph = { label: 'the graph of the caller' };

describe('the registry of a library entry', () => {
  it('keeps each command under its name', () => {
    expect(Object.keys(withFilledNames({ first: command({}), second: command({}) }, NAMES))).toStrictEqual(['first', 'second']);
  });

  it('names the bins of the packages in the message of an error of execute, and keeps the type, the status and the code', async () => {
    const filled = only({ execute: async () => err({ type: 'api_error', status: 403, code: 'Forbidden', message: RAW }) });
    expect(await filled.execute(GRAPH, {})).toStrictEqual(err({ type: 'api_error', status: 403, code: 'Forbidden', message: FILLED }));
  });

  it('gives execute the graph, the params and the file reader of the caller', async () => {
    const files = { readText: async () => ok('ids') };
    const filled = only({ execute: async (graph, params, reader) => ok({ graph, params, reader }) });
    expect(await filled.execute(GRAPH, { messageId: 'm1' }, files as never)).toStrictEqual(ok({ graph: GRAPH, params: { messageId: 'm1' }, reader: files }));
  });

  it('names the bins in the note of an answer, and changes no other field: a mail from Graph can hold the same text', async () => {
    const answer = { note: RAW, body: RAW, value: [{ note: RAW }], count: 2 };
    const filled = only({ execute: async () => ok(answer) });
    expect(await filled.execute(GRAPH, {})).toStrictEqual(ok({ note: FILLED, body: RAW, value: [{ note: RAW }], count: 2 }));
  });

  it('returns an answer that is not a record, or that has a note that is not text, as it is', async () => {
    for (const answer of [RAW, [RAW], null, 7, { note: 7, body: RAW }, { note: [RAW] }]) {
      const filled = only({ execute: async () => ok(answer) });
      expect(await filled.execute(GRAPH, {})).toStrictEqual(ok(answer));
    }
  });

  it('names the bins in each text of the meta, and keeps the fields that are not text', () => {
    expect(only({}).meta).toStrictEqual({
      ...META,
      summary: `Summary. ${FILLED}`,
      options: [{ name: 'message-id', key: 'messageId', required: true, description: 'From `office-read list-mail-messages`.' }],
      example: 'office-read get-widget --message-id m1',
    });
  });

  it('names the bins in the error and in the note of a local run, and gives it the file system and the params of the caller', async () => {
    const refused = only({ executeLocal: async () => err({ type: 'validation_error', message: RAW }) });
    expect(await refused.executeLocal?.({ label: 'fs' } as never, {})).toStrictEqual(err({ type: 'validation_error', message: FILLED }));
    const done = only({ executeLocal: async (fs, params) => ok({ note: RAW, fs, params }) });
    expect(await done.executeLocal?.({ label: 'fs' } as never, { path: 'a.docx' })).toStrictEqual(ok({ note: FILLED, fs: { label: 'fs' }, params: { path: 'a.docx' } }));
  });

  it('adds no local run and no plan to a command that has none', () => {
    expect(Object.keys(only({})).toSorted((a, b) => a.localeCompare(b))).toStrictEqual(['execute', 'meta', 'schema']);
  });

  it('names the bins in the error of a plan that fails', async () => {
    const filled = only({ plan: async () => err({ type: 'validation_error', code: 'bad_id', message: RAW }) });
    expect(await filled.plan?.(GRAPH, {})).toStrictEqual(err({ type: 'validation_error', code: 'bad_id', message: FILLED }));
  });

  it('keeps the changes and the skipped items of a plan, and gives the plan the graph, the params and the file reader', async () => {
    const changes = [{ action: 'move', target: `${RAW}`, before: { id: 'a' } }];
    const skipped = [{ target: 't', before: { id: 'b' }, reason: 'already there' }];
    const filled = only({ plan: async (graph, params, reader) => ok({ changes, skipped, apply: async () => ok({ value: { graph, params, reader }, changes: [] }) }) });
    const planned = await filled.plan?.(GRAPH, { id: 'a' }, 'reader' as never);
    if (planned?.ok !== true) throw new Error('expected a plan');
    expect([planned.value.changes, planned.value.skipped]).toStrictEqual([changes, skipped]);
    expect(await planned.value.apply()).toStrictEqual(ok({ value: { graph: GRAPH, params: { id: 'a' }, reader: 'reader' }, changes: [] }));
  });

  it('names the bins in the error of the write of a plan, and in the note of its answer', async () => {
    const applied = [{ action: 'move', target: 't', before: { id: 'a' }, after: { id: 'b' }, undo: { kind: 'move', data: {} } }];
    const failing = only({ plan: async () => ok({ changes: [], apply: async () => err({ type: 'network_error', message: RAW }) }) });
    const done = only({ plan: async () => ok({ changes: [], apply: async () => ok({ value: { note: RAW, id: RAW }, changes: applied }) }) });
    const failed = await failing.plan?.(GRAPH, {});
    const succeeded = await done.plan?.(GRAPH, {});
    if (failed?.ok !== true || succeeded?.ok !== true) throw new Error('expected two plans');
    expect(await failed.value.apply()).toStrictEqual(err({ type: 'network_error', message: FILLED }));
    expect(await succeeded.value.apply()).toStrictEqual(ok({ value: { note: FILLED, id: RAW }, changes: applied }));
  });
});
