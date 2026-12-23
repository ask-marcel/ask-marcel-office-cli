import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import type { CommandPackage } from '../use-cases/commands/command-package.ts';
import { buildMcpShell } from './mcp-shell.ts';
import { runRegistryCommand } from './run-registry-command.ts';

/*
 * One MCP answer held a converted file of any size, and a client closes the
 * connection above its own limit. A long text is refused, as base64 is, and the
 * error says to use `outputPath` (MCP audit 2026-12-23, G2).
 */

type Answer = { readonly failed: boolean; readonly text: string };

const packageOf = (text: string): CommandPackage => {
  const archive = {
    count: 2,
    files: [
      { path: 'a.md', text },
      { path: 'b.bin', note: 'binary', images: [{ path: 'i.png', base64: 'QUJD' }] },
    ],
  };
  return fakeCommandPackage({
    registry: {
      'convert-widget': { ...fakeCommand({ producesBytes: true }), execute: async () => ok({ contentType: 'text/markdown', size: text.length, text }) },
      'convert-widget-zip': { ...fakeCommand({}), execute: async () => ok(archive) },
      'list-widgets': { ...fakeCommand({}), execute: async () => ok({ value: [{ body: text }] }) },
    },
  });
};

const run = async (fs: FileSystemFake, args: Record<string, unknown>, text: string): Promise<Answer> => {
  const server = buildMcpShell({ commandPackage: packageOf(text), graph: fakeGraphClient(), fs });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const result = (await client.callTool({ name: 'run-command', arguments: args })) as { isError?: boolean; content: ReadonlyArray<{ text?: string }> };
  return { failed: result.isError === true, text: result.content.map((part) => part.text ?? '').join('') };
};

describe('a long text over MCP', () => {
  const LONG = 'é'.repeat(500_001);

  it.each([
    ['a converted file', { command: 'convert-widget' }],
    ['a converted zip', { command: 'convert-widget-zip' }],
    ['a converted zip whose images go to a folder', { command: 'convert-widget-zip', outputDir: '/work/images' }],
  ])('is refused above 1 MB for %s, and the error says to use outputPath', async (_label, args) => {
    const { failed, text } = await run(createFileSystemFake(), args, LONG);
    expect(failed).toBe(true);
    expect(text).toContain(
      `${args.command} returned 1.0 MB of text, more than the limit of 1 MB for one answer. Run the command again with \`outputPath\` (the path of a new file): the text goes to the file, and the answer has \`savedTo\` in its place.`
    );
    expect(text).toContain('code: text_too_large');
    expect(text.length).toBeLessThan(2_000);
  });

  it('goes whole to the file of outputPath', async () => {
    const fs = createFileSystemFake();
    expect((await run(fs, { command: 'convert-widget', outputPath: '/work/a.md' }, LONG)).failed).toBe(false);
    expect(fs.snapshot('/work/a.md')).toBe(LONG);
  });

  it('is in the answer when it has 1 MB or less, or when it is JSON that outputPath cannot take', async () => {
    const limit = 'a'.repeat(1_000_000);
    expect((await run(createFileSystemFake(), { command: 'convert-widget' }, limit)).text).toContain(limit);
    expect((await run(createFileSystemFake(), { command: 'convert-widget-zip', outputDir: '/work/images' }, 'short text')).text).toContain('short text');
    expect((await run(createFileSystemFake(), { command: 'list-widgets' }, LONG)).failed).toBe(false);
  });
});

describe('a long text on the command line', () => {
  it('is printed, as before', async () => {
    const commandPackage = packageOf('a'.repeat(1_000_001));
    const deps = { graph: fakeGraphClient(), fs: createFileSystemFake(), commandPackage };
    const command = commandPackage.registry['convert-widget'] ?? fakeCommand();
    expect((await runRegistryCommand(deps, { name: 'convert-widget', command, params: {}, surface: 'cli' })).ok).toBe(true);
  });
});
