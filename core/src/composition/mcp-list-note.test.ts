import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { buildMcpShell } from './mcp-shell.ts';

/*
 * A package can end the answer of list-commands with a note of its own. The
 * write package says there how many of its commands are on (ADR 0006).
 */

const listCommands = async (listNote: (() => Promise<string>) | undefined, category?: string): Promise<string> => {
  const server = buildMcpShell({ commandPackage: fakeCommandPackage(), graph: fakeGraphClient(), fs: createFileSystemFake(), ...(listNote === undefined ? {} : { listNote }) });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const result = (await client.callTool({ name: 'list-commands', arguments: category === undefined ? {} : { category } })) as {
    readonly content: ReadonlyArray<{ readonly text?: string }>;
  };
  // The manifest carries the time of the call, which differs between two calls.
  return result.content
    .map((part) => part.text ?? '')
    .join('')
    .replace(/^generatedAt: .*$/m, 'generatedAt: (time)');
};

describe('the note of a package on list-commands', () => {
  it('ends the manifest, after an empty line, and is asked again at each call', async () => {
    let calls = 0;
    const note = async (): Promise<string> => `Note ${++calls}.`;
    const plain = await listCommands(undefined);

    expect(await listCommands(note)).toBe(`${plain}\nNote 1.\n`);
    expect(await listCommands(note)).toBe(`${plain}\nNote 2.\n`);
  });

  it('ends the manifest of one category too', async () => {
    const plain = await listCommands(undefined, 'drive');

    expect(await listCommands(async () => 'Two of three widgets are on.', 'drive')).toBe(`${plain}\nTwo of three widgets are on.\n`);
  });

  it('is not on the answer of an unknown category', async () => {
    expect(await listCommands(async () => 'A note.', 'nope')).not.toContain('A note.');
  });
});
