import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import type { Command } from '../use-cases/commands/command-types.ts';
import { buildMcpShell } from './mcp-shell.ts';

/*
 * The arguments beside `params`. The docs of a command show the flag `--dry-run`,
 * so an agent can send `dry-run` in the place of `dryRun`. The gateway dropped
 * such a key, and the write ran for real (MCP audit 2026-12-23, G1).
 */

type Ran = Array<string>;

const recording = (ran: Ran, name: string, meta: Partial<Command['meta']>): Command => ({
  ...fakeCommand(meta),
  execute: async () => {
    ran.push(name);
    return ok({ done: true });
  },
});

const connect = async (ran: Ran): Promise<Client> => {
  const registry = {
    'list-widgets': recording(ran, 'list-widgets', {}),
    'save-widget-draft': recording(ran, 'save-widget-draft', { graphMethod: 'POST', effect: 'draft' }),
    'drop-widget-draft': recording(ran, 'drop-widget-draft', { graphMethod: 'DELETE', effect: 'delete' }),
  };
  const server = buildMcpShell({ commandPackage: fakeCommandPackage({ registry }), graph: fakeGraphClient(), fs: createFileSystemFake() });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  return client;
};

type Call = { readonly name: string; readonly arguments: Record<string, unknown>; readonly _meta?: Record<string, unknown> };
type Answer = { readonly failed: boolean; readonly text: string; readonly ran: Ran };

const answerOf = async (call: Call): Promise<Answer> => {
  const ran: Ran = [];
  const result = (await (await connect(ran)).callTool(call)) as { isError?: boolean; content: ReadonlyArray<{ text?: string }> };
  return { failed: result.isError === true, text: result.content.map((part) => part.text ?? '').join(''), ran };
};

const save = async (extra: Record<string, unknown>): Promise<Answer> => answerOf({ name: 'run-write-command', arguments: { command: 'save-widget-draft', params: {}, ...extra } });

describe('an argument that a tool does not have', () => {
  it.each(['dry-run', 'dry_run', '--dry-run', 'dryrun', 'DRY_RUN', 'DryRun'])('stops a write and names dryRun when the caller wrote %s', async (wrong) => {
    const { failed, text, ran } = await save({ [wrong]: true });
    expect(ran).toEqual([]);
    expect(failed).toBe(true);
    expect(text).toContain(
      `\`${wrong}\` is not an argument of this tool, so nothing ran. Did you mean \`dryRun\`? The arguments are \`command\`, \`params\`, \`outputPath\`, \`outputDir\`, \`dryRun\`.`
    );
  });

  it('stops a command that deletes', async () => {
    const { failed, text, ran } = await answerOf({ name: 'run-destructive-command', arguments: { command: 'drop-widget-draft', 'dry-run': true } });
    expect({ failed, ran }).toEqual({ failed: true, ran: [] });
    expect(text).toContain('Did you mean `dryRun`?');
  });

  it('stops a read, and says that an option of the command goes inside params', async () => {
    const { failed, text, ran } = await answerOf({ name: 'run-command', arguments: { command: 'list-widgets', top: 5 } });
    expect({ failed, ran }).toEqual({ failed: true, ran: [] });
    expect(text).toContain(
      '`top` is not an argument of this tool, so nothing ran. The arguments are `command`, `params`, `outputPath`, `outputDir`. An option of the command goes inside `params`.'
    );
  });

  it('gives each wrong name its own suggestion when there are two', async () => {
    const { text, ran } = await save({ 'dry-run': true, output_path: 'a.md' });
    expect(ran).toEqual([]);
    expect(text).toContain(
      '`dry-run`, `output_path` are not arguments of this tool, so nothing ran. For `dry-run`, did you mean `dryRun`? For `output_path`, did you mean `outputPath`?'
    );
  });

  it('is refused by list-commands and get-command-docs, with no word about params', async () => {
    const listed = await answerOf({ name: 'list-commands', arguments: { categories: 'mail' } });
    expect(listed.failed).toBe(true);
    expect(listed.text).toEndWith('`categories` is not an argument of this tool, so nothing ran. Did you mean `category`? The arguments are `category`.');
    const docs = await answerOf({ name: 'get-command-docs', arguments: { command: 'list-widgets', name: 'x' } });
    expect(docs.failed).toBe(true);
    expect(docs.text).toEndWith('`name` is not an argument of this tool, so nothing ran. The arguments are `command`.');
  });
});

describe('the value of dryRun', () => {
  it.each([
    ['the text "true"', 'true'],
    ['a number', 1],
    ['null', null],
  ])('stops the write when it is %s', async (_label, dryRun) => {
    const { failed, text, ran } = await save({ dryRun });
    expect({ failed, ran }).toEqual({ failed: true, ran: [] });
    expect(text).toContain('expected boolean');
    expect(text).toContain('at dryRun');
  });
});

describe('a call with the right arguments', () => {
  it('runs when the client adds _meta to the request', async () => {
    const call = { name: 'run-write-command', arguments: { command: 'save-widget-draft', params: {} }, _meta: { progressToken: 7, 'example.com/trace': 'abc' } };
    expect(await answerOf(call)).toMatchObject({ failed: false, ran: ['save-widget-draft'] });
  });

  it('shows a client in each input schema that no other argument is possible', async () => {
    const { tools } = await (await connect([])).listTools();
    expect(tools.map((tool) => [tool.name, tool.inputSchema['additionalProperties']])).toEqual([
      ['list-commands', false],
      ['get-command-docs', false],
      ['run-command', false],
      ['run-write-command', false],
      ['run-destructive-command', false],
    ]);
  });
});
