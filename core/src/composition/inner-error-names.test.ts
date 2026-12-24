import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { err, ok } from '../domain/result.ts';
import { fakeCommand, fakeReadPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { withFilledNames } from '../use-cases/commands/filled-commands.ts';
import { buildMcpShell } from './mcp-shell.ts';
import { runRegistryCommand } from './run-registry-command.ts';

// A command that succeeds with the error of one call inside its answer, beside a
// mail with the same text: the error names the real programs, the mail stays.
const RAW = 'Run `{auth-bin} status`, or `{bin} help-json`.';
const FILLED = 'Run `widget-auth status`, or `widget-cli help-json`.';

const graph = fakeGraphClient({
  get: async () => err({ type: 'api_error', status: 403, message: RAW }),
});
const commandPackage = fakeReadPackage({
  registry: {
    'list-widgets': {
      ...fakeCommand(),
      execute: async (given) => {
        const link = await given.get('/widgets');
        return ok({
          body: RAW,
          links: [link.ok ? {} : { error: link.error.message }],
        });
      },
    },
  },
});
const command = commandPackage.registry['list-widgets'] ?? fakeCommand();
const ANSWER = { body: RAW, links: [{ error: FILLED }] };

describe('an error inside an answer that succeeded', () => {
  it('names the real programs on the command line', async () => {
    const result = await runRegistryCommand({ graph, fs: createFileSystemFake(), commandPackage }, { name: 'list-widgets', command, params: {}, surface: 'cli' });

    expect(result).toEqual(ok(ANSWER));
  });

  it('names them over MCP', async () => {
    const server = buildMcpShell({
      commandPackage,
      graph,
      fs: createFileSystemFake(),
      version: '1.2.3',
    });
    const client = new Client({ name: 'test client', version: '1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);

    const answer = JSON.stringify(
      await client.callTool({
        name: 'run-command',
        arguments: { command: 'list-widgets' },
      })
    );

    expect(answer).toContain(`error: ${FILLED}`);
    expect(answer).toContain(`body: ${RAW}`);
  });

  it('names them in a program that uses the library', async () => {
    const filled = withFilledNames({ 'list-widgets': command }, commandPackage)['list-widgets'];

    expect(await filled?.execute(graph, {})).toEqual(ok(ANSWER));
  });

  it('names them in the plan of a write in a program that uses the library', async () => {
    const write = {
      ...fakeCommand(),
      plan: async (given: typeof graph) => {
        const link = await given.get('/widgets');
        const links = [link.ok ? {} : { error: link.error.message }];
        return ok({ changes: [], apply: async () => ok({ value: { body: RAW, links }, changes: [] }) });
      },
    };
    const planned = await withFilledNames({ 'add-widget': write }, commandPackage)['add-widget']?.plan?.(graph, {});
    if (planned?.ok !== true) throw new Error('the plan failed');

    expect(await planned.value.apply()).toEqual(ok({ value: ANSWER, changes: [] }));
  });
});
