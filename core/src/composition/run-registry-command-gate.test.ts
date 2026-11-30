import { describe, expect, it } from 'bun:test';
import { z } from 'zod';
import { err, ok } from '../domain/result.ts';
import type { WriteGraph } from '../infra/write-graph.ts';
import { writeCommandOf } from '../use-cases/commands/command-graph.ts';
import type { Command, WriteCommand } from '../use-cases/commands/command-types.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeWriteGraph } from '../test-helpers/write-graph-fake.ts';
import { runRegistryCommand } from './run-registry-command.ts';
import type { CommandGate } from './run-registry-command.ts';

/*
 * The gate of a package (ADR 0006): it decides before the command runs. A
 * refusal stops the run before any Graph call. A pass with a note is the
 * dry-run of a command that is off: the answer carries the note.
 */

// A draft command with a plan; `calls` counts each call of the graph.
const scenario = (): { readonly command: Command<WriteGraph>; readonly graph: WriteGraph; readonly calls: string[] } => {
  const calls: string[] = [];
  const graph = fakeWriteGraph({
    post: async (path) => {
      calls.push(`post ${path}`);
      return ok({ id: 'draft-1' });
    },
  });
  const command: WriteCommand = {
    schema: z.object({}),
    execute: async (g) => g.post('/me/messages', {}),
    meta: { ...fakeCommand().meta, graphMethod: 'POST', effect: 'draft' },
    plan: async () => ok({ changes: [{ action: 'create-draft', target: '/me/messages', before: {} }], apply: async () => ok({ value: {}, changes: [] }) }),
  };
  return { command: writeCommandOf(command), graph, calls };
};

const run = async (
  gate: CommandGate | undefined,
  options: { readonly dryRun?: boolean; readonly surface?: 'cli' | 'mcp' } = {}
): Promise<{ readonly answer: unknown; readonly calls: ReadonlyArray<string> }> => {
  const { command, graph, calls } = scenario();
  const deps = { graph, fs: createFileSystemFake(), commandPackage: fakeCommandPackage({}), ...(gate === undefined ? {} : { gate }) };
  const result = await runRegistryCommand(deps, { name: 'create-mail-draft', command, params: {}, surface: options.surface ?? 'cli', dryRun: options.dryRun === true });
  return { answer: result.ok ? result.value : result.error, calls };
};

const REFUSAL = { message: 'create-mail-draft is off.', code: 'write_command_off', source: 'cli' } as const;

describe('a command of a package that has a gate', () => {
  it('does not run, and makes no Graph call, when the gate refuses it', async () => {
    const { answer, calls } = await run(async () => err(REFUSAL));

    expect(answer).toStrictEqual(REFUSAL);
    expect(calls).toStrictEqual([]);
  });

  it('runs as it is when the gate passes it', async () => {
    const { answer, calls } = await run(async () => ok({}));

    expect(answer).toStrictEqual({ id: 'draft-1' });
    expect(calls).toStrictEqual(['post /me/messages']);
  });

  it('shows its dry-run with the note of the gate when the gate passes it with a note', async () => {
    const { answer } = await run(async () => ok({ offNote: 'create-mail-draft is off.' }), { dryRun: true });

    expect(answer).toStrictEqual({
      dryRun: true,
      command: 'create-mail-draft',
      changes: [{ action: 'create-draft', target: '/me/messages', before: {} }],
      commandOff: true,
      note: 'create-mail-draft is off.',
    });
  });

  it('gives the gate the command name, the surface and whether the run is a dry-run', async () => {
    const asked: unknown[] = [];
    const gate: CommandGate = async (request) => {
      asked.push(request);
      return ok({});
    };

    await run(gate, { dryRun: true, surface: 'mcp' });
    await run(gate);

    expect(asked).toStrictEqual([
      { name: 'create-mail-draft', surface: 'mcp', dryRun: true },
      { name: 'create-mail-draft', surface: 'cli', dryRun: false },
    ]);
  });

  it('runs with no gate', async () => {
    expect((await run(undefined)).answer).toStrictEqual({ id: 'draft-1' });
  });
});
