import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import type { GraphError } from '../domain/graph-error.ts';
import { err } from '../domain/result.ts';
import { fakeCommand, fakeReadPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { createLoggerFake } from '../test-helpers/logger-fake.ts';
import type { CommandPackage } from '../use-cases/commands/command-package.ts';
import { buildCliShell } from './cli-shell.ts';
import { buildMcpShell } from './mcp-shell.ts';

/*
 * A command that knows the next step gives it as the `hint` of its error. Both
 * front ends print it, and it goes before the hint of the table: for the code
 * `itemNotFound` the table has one too.
 */

const OWN: GraphError = { type: 'api_error', status: 502, code: 'itemNotFound', message: 'Bad Gateway', hint: 'Look with `{bin} list-widgets` first.' };
const HINT = 'Look with `widget-cli list-widgets` first.';

const packageOf = (error: GraphError): CommandPackage => ({ ...fakeReadPackage(), registry: { 'get-widget': { ...fakeCommand(), execute: async () => err(error) } } });

const cliOutput = async (error: GraphError, format: string): Promise<string> => {
  const cli = buildCliShell({ commandPackage: packageOf(error), graph: fakeGraphClient(), logger: createLoggerFake(), fs: createFileSystemFake() });
  const original = process.stdout.write.bind(process.stdout);
  let captured = '';
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    captured += String(chunk);
    return true;
  };
  try {
    await cli.parseAsync(['node', 'widget-cli', '--output', format, 'get-widget']);
  } finally {
    process.stdout.write = original;
  }
  return captured;
};

const mcpOutput = async (error: GraphError): Promise<unknown> => {
  const server = buildMcpShell({ commandPackage: packageOf(error), graph: fakeGraphClient(), fs: createFileSystemFake() });
  const [clientSide, serverSide] = InMemoryTransport.createLinkedPair();
  const client = new Client({ name: 'test', version: '0' });
  await Promise.all([server.connect(serverSide), client.connect(clientSide)]);
  return client.callTool({ name: 'run-command', arguments: { command: 'get-widget' } });
};

describe('the hint that a command gives with its error', () => {
  it('is in the text and in the JSON of the command line, in place of the hint of the table', async () => {
    expect(await cliOutput(OWN, 'text')).toBe(`error: Bad Gateway\ncode: itemNotFound\nhint: ${HINT}\nsource: graph\n`);
    expect(JSON.parse(await cliOutput(OWN, 'json'))).toEqual({ ok: false, error: 'Bad Gateway', errorCode: 'itemNotFound', hint: HINT, source: 'graph' });
  });

  it('is in the answer over MCP', async () => {
    expect(await mcpOutput(OWN)).toEqual({ content: [{ type: 'text', text: `error: Bad Gateway\ncode: itemNotFound\nhint: ${HINT}\nsource: graph\n` }], isError: true });
  });

  it('leaves the hint of the table when the command gives none', async () => {
    const text = await cliOutput({ type: 'api_error', status: 502, code: 'itemNotFound', message: 'Bad Gateway' }, 'text');
    expect(text).toContain('hint: ');
    expect(text).not.toContain(HINT);
  });
});
