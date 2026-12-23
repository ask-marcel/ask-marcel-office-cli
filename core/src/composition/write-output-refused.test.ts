import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import type { CommandMeta } from '../use-cases/commands/command-types.ts';
import { buildMcpShell } from './mcp-shell.ts';
import type { RunRegistryCommandRequest } from './run-registry-command.ts';
import { runRegistryCommand } from './run-registry-command.ts';

/*
 * A write that gives no file ran, and then its answer was the error
 * `no_inlined_bytes`, with no run id. An agent that tried again made a second
 * draft (review of the MCP answers, 2026-12-23).
 */

const run = async (
  meta: Partial<CommandMeta>,
  output: Partial<RunRegistryCommandRequest>,
  value: unknown = { id: 'draft-1' }
): Promise<{ readonly result: unknown; readonly ran: number; readonly fs: FileSystemFake }> => {
  let ran = 0;
  const execute = async (): Promise<ReturnType<typeof ok>> => {
    ran += 1;
    return ok(value);
  };
  const command = { ...fakeCommand(meta), execute };
  const fs = createFileSystemFake();
  const commandPackage = fakeCommandPackage({ registry: { 'save-widget': command } });
  const result = await runRegistryCommand({ graph: fakeGraphClient(), fs, commandPackage }, { name: 'save-widget', command, params: {}, surface: 'cli', ...output });
  return { result, ran, fs };
};

const WRITE: Partial<CommandMeta> = { graphMethod: 'POST', effect: 'draft' };

const PATH_REFUSAL = {
  ok: false,
  error: {
    message: '--output-path: save-widget gives no file. No file was written, and nothing ran: no change was made. Run it again without --output-path.',
    code: 'no_inlined_bytes',
  },
};
const DIR_REFUSAL = {
  ok: false,
  error: { message: '--output-dir: save-widget gives no images. No file was written, and nothing ran: no change was made. Run it again without --output-dir.', code: 'no_media' },
};

describe('a write that gives no file', () => {
  it('does not run with --output-path, and the error says that nothing ran', async () => {
    const { result, ran } = await run(WRITE, { outputPath: 'answer.md' });
    expect([result, ran]).toEqual([PATH_REFUSAL, 0]);
  });

  it('does not run with --output-dir, nor with both', async () => {
    const dir = await run(WRITE, { outputDir: 'images' });
    expect([dir.result, dir.ran]).toEqual([DIR_REFUSAL, 0]);
    const both = await run(WRITE, { outputDir: 'images', outputPath: 'answer.md' });
    expect([both.result, both.ran]).toEqual([PATH_REFUSAL, 0]);
  });

  it('runs one time with neither', async () => {
    expect((await run(WRITE, {})).ran).toBe(1);
  });

  it('names outputPath over MCP', async () => {
    const commandPackage = fakeCommandPackage({ registry: { 'save-widget': fakeCommand(WRITE) } });
    const server = buildMcpShell({ commandPackage, graph: fakeGraphClient(), fs: createFileSystemFake() });
    const client = new Client({ name: 'test client', version: '1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
    const answer = await client.callTool({ name: 'run-write-command', arguments: { command: 'save-widget', outputPath: 'answer.md' } });
    expect(answer['isError']).toBe(true);
    expect(JSON.stringify(answer['content'])).toContain(
      '`outputPath`: save-widget gives no file. No file was written, and nothing ran: no change was made. Run it again without `outputPath`.'
    );
  });
});

describe('a command that gives a file', () => {
  it('runs and writes it, for a conversion that is a write', async () => {
    const { ran, fs } = await run(
      { graphMethod: 'POST', effect: 'transient-upload', producesBytes: true },
      { outputPath: '/w/a.txt' },
      { contentType: 'text/plain', size: 2, text: 'hi' }
    );
    expect([ran, fs.snapshot('/w/a.txt')]).toEqual([1, 'hi']);
  });

  it('runs and writes its images, for a write that gives images', async () => {
    const { ran, fs } = await run(
      { graphMethod: 'POST', effect: 'transient-upload', producesMedia: true },
      { outputDir: '/w' },
      { count: 1, media: [{ path: 'a.png', base64: 'QUJD' }] }
    );
    expect([ran, fs.has('/w/a.png')]).toEqual([1, true]);
  });

  it('still runs for a read, because the zip conversions give a file and have no mark', async () => {
    const { ran, fs } = await run({}, { outputPath: '/w/a.md' }, { count: 1, files: [{ path: 'a', text: 'hi' }] });
    expect([ran, fs.snapshot('/w/a.md')]).toEqual([1, '# File: a\n\nhi\n']);
  });
});
