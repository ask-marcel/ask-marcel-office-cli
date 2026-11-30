import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { err } from '../domain/result.ts';
import { fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { createLoggerFake } from '../test-helpers/logger-fake.ts';
import { buildCliShell } from './cli-shell.ts';
import { buildMcpShell } from './mcp-shell.ts';
import type { CommandGate, GateRequest } from './run-registry-command.ts';

/*
 * Both shells give the gate of the package (ADR 0006) to the run of a registry
 * command: the CLI as surface `cli`, the MCP gateway as surface `mcp`. A
 * refusal of the gate is the error of the command.
 */

// A gate that refuses each command and keeps what it was asked.
const refusingGate = (): { readonly gate: CommandGate; readonly asked: GateRequest[] } => {
  const asked: GateRequest[] = [];
  return {
    asked,
    gate: async (request) => {
      asked.push(request);
      return err({ message: `${request.name} is off.`, code: 'write_command_off', source: 'cli' });
    },
  };
};

const captureStdout = async (run: () => Promise<unknown>): Promise<string> => {
  const original = process.stdout.write.bind(process.stdout);
  let out = '';
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    out += typeof chunk === 'string' ? chunk : new TextDecoder().decode(chunk);
    return true;
  };
  try {
    await run();
  } finally {
    process.stdout.write = original;
  }
  return out;
};

describe('the gate of a package in the shells', () => {
  it('refuses a CLI command with the error of the gate, and reports the failure', async () => {
    const { gate, asked } = refusingGate();
    let failures = 0;
    const cli = buildCliShell({
      commandPackage: fakeCommandPackage(),
      graph: fakeGraphClient(),
      logger: createLoggerFake(),
      fs: createFileSystemFake(),
      gate,
      onCommandError: () => {
        failures += 1;
      },
    });

    const out = await captureStdout(() => cli.parseAsync(['node', 'widget-cli', '--output', 'json', 'list-widgets']));

    expect(JSON.parse(out)).toMatchObject({ ok: false, error: 'list-widgets is off.', errorCode: 'write_command_off', source: 'cli' });
    expect(failures).toBe(1);
    expect(asked).toStrictEqual([{ name: 'list-widgets', surface: 'cli', dryRun: false }]);
  });

  it('refuses an MCP run with the error of the gate', async () => {
    const { gate, asked } = refusingGate();
    const server = buildMcpShell({ commandPackage: fakeCommandPackage(), graph: fakeGraphClient(), fs: createFileSystemFake(), gate });
    const client = new Client({ name: 'test client', version: '1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);

    const result = (await client.callTool({ name: 'run-command', arguments: { command: 'list-widgets' } })) as {
      readonly isError?: boolean;
      readonly content: ReadonlyArray<{ readonly text?: string }>;
    };

    expect(result.isError).toBe(true);
    expect(result.content[0]?.text).toStartWith('error: list-widgets is off.');
    expect(asked).toStrictEqual([{ name: 'list-widgets', surface: 'mcp', dryRun: false }]);
  });
});
