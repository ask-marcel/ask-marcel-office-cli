import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { buildMcpShell } from './mcp-shell.ts';

/*
 * The name of an image comes from inside a document, so `outputDir` could
 * replace a file that the document chose. Over MCP it writes new files only, and
 * a call that fails leaves none of its files, so it can run again.
 */

type Answer = { readonly failed: boolean; readonly text: string };

const image = (path: string): Record<string, unknown> => ({ path, contentType: 'image/png', sizeBytes: 3, base64: 'QUJD' });

const run = async (fs: FileSystemFake, args: Record<string, unknown>, text = 'short'): Promise<Answer> => {
  const archive = { count: 1, files: [{ path: 'a.docx', text, images: [image('1.png'), image('2.png')] }] };
  const registry = {
    'get-widget-images': { ...fakeCommand({ producesMedia: true }), execute: async () => ok({ count: 2, media: [image('1.png'), image('2.png')] }) },
    'convert-widget-zip': { ...fakeCommand({}), execute: async () => ok(archive) },
  };
  const server = buildMcpShell({ commandPackage: fakeCommandPackage({ registry }), graph: fakeGraphClient(), fs });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const result = (await client.callTool({ name: 'run-command', arguments: args })) as { isError?: boolean; content: ReadonlyArray<{ text?: string }> };
  return { failed: result.isError === true, text: result.content.map((part) => part.text ?? '').join('') };
};

describe('outputDir over MCP', () => {
  it('replaces no file, and writes no other image of the call', async () => {
    const fs = createFileSystemFake();
    fs.seed('/work/2.png', 'my own picture');
    const { failed, text } = await run(fs, { command: 'get-widget-images', outputDir: '/work' });
    expect(failed).toBe(true);
    expect(text).toContain('`outputDir`: /work/2.png is there already, and over MCP a command never replaces a file. No file was written. Give a new folder.');
    expect(text).toContain('code: file_exists');
    expect(fs.snapshot('/work/2.png')).toBe('my own picture');
    expect(fs.has('/work/1.png')).toBe(false);
  });

  it('writes each image to a new folder', async () => {
    const fs = createFileSystemFake();
    expect((await run(fs, { command: 'get-widget-images', outputDir: '/work' })).failed).toBe(false);
    expect([fs.has('/work/1.png'), fs.has('/work/2.png')]).toEqual([true, true]);
  });

  it('leaves no image when the text of the same call is refused, so the call can run again', async () => {
    const fs = createFileSystemFake();
    const long = await run(fs, { command: 'convert-widget-zip', outputDir: '/work' }, 'a'.repeat(1_000_001));
    expect(long.text).toContain('code: text_too_large');
    expect(fs.has('/work/a.docx_1.png')).toBe(false);
    fs.seed('/work/all.md', 'my own notes');
    expect((await run(fs, { command: 'convert-widget-zip', outputDir: '/work', outputPath: '/work/all.md' })).text).toContain('code: file_exists');
    expect([fs.has('/work/a.docx_1.png'), fs.snapshot('/work/all.md')]).toEqual([false, 'my own notes']);
    expect((await run(fs, { command: 'convert-widget-zip', outputDir: '/work', outputPath: '/work/new.md' })).failed).toBe(false);
    expect([fs.has('/work/a.docx_1.png'), fs.has('/work/new.md')]).toEqual([true, true]);
  });
});
