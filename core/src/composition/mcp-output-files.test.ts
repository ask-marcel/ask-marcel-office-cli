import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { afterEach, describe, expect, it } from 'bun:test';
import { existsSync, lstatSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ok } from '../domain/result.ts';
import { createBunFileSystem } from '../infra/filesystem-bun.ts';
import { createNodeFileSystem } from '../infra/filesystem-node.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import type { AtomicFileWrites, FileSystem } from '../use-cases/ports/filesystem.ts';
import { buildMcpShell } from './mcp-shell.ts';
import { runRegistryCommand } from './run-registry-command.ts';

/*
 * An agent gives `outputPath`, and the text of a mail or a file can talk an
 * agent into a path. So over MCP a path that exists is refused (MCP audit
 * 2026-12-23, G3).
 */

type Files = FileSystem & AtomicFileWrites;
type Answer = { readonly failed: boolean; readonly text: string };

const IMAGE = Buffer.from('new bytes').toString('base64');
const registryOf = (text: string): Parameters<typeof fakeCommandPackage>[0] => {
  const archive = {
    count: 2,
    files: [
      { path: 'a.md', text },
      {
        path: 'b.bin',
        note: 'binary',
        images: [{ path: 'i.png', base64: IMAGE }],
      },
    ],
  };
  return {
    registry: {
      'convert-widget': {
        ...fakeCommand({ producesBytes: true }),
        execute: async () => ok({ contentType: 'text/markdown', size: text.length, text }),
      },
      'get-widget-photo': {
        ...fakeCommand({ producesBytes: true }),
        execute: async () => ok({ contentType: 'image/png', size: 9, base64: IMAGE }),
      },
      'convert-widget-zip': {
        ...fakeCommand({}),
        execute: async () => ok(archive),
      },
    },
  };
};

const connect = async (fs: Files, text: string): Promise<Client> => {
  const server = buildMcpShell({
    commandPackage: fakeCommandPackage(registryOf(text)),
    graph: fakeGraphClient(),
    fs,
  });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  return client;
};

const run = async (fs: Files, args: Record<string, unknown>, text = 'new text'): Promise<Answer> => {
  const result = (await (await connect(fs, text)).callTool({ name: 'run-command', arguments: args })) as {
    isError?: boolean;
    content: ReadonlyArray<{ text?: string }>;
  };
  return {
    failed: result.isError === true,
    text: result.content.map((part) => part.text ?? '').join(''),
  };
};

const dirs: Array<string> = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'mcp-output-'));
  dirs.push(dir);
  return dir;
};

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

const ADAPTERS: ReadonlyArray<readonly [string, () => Files]> = [
  ['the Node adapter', createNodeFileSystem],
  ['the Bun adapter', createBunFileSystem],
];

describe.each(ADAPTERS)('outputPath over MCP, on %s', (_name, create) => {
  it.each(['convert-widget', 'get-widget-photo', 'convert-widget-zip'])('keeps the file that is there when %s is asked to write on it', async (command) => {
    const path = join(scratch(), 'notes.md');
    writeFileSync(path, 'my own notes');
    const { failed, text } = await run(create(), {
      command,
      outputPath: path,
    });
    expect(failed).toBe(true);
    expect(text).toContain(`\`outputPath\`: ${path} is there already, and over MCP a command never replaces a file. Nothing was written. Give the path of a new file.`);
    expect(text).toContain('code: file_exists');
    expect(readFileSync(path, 'utf8')).toBe('my own notes');
  });

  it('writes a text and an image to a new path, in a folder that it makes', async () => {
    const dir = scratch();
    expect(
      (
        await run(create(), {
          command: 'convert-widget',
          outputPath: join(dir, 'new/a.md'),
        })
      ).text
    ).toContain('savedTo');
    expect(
      (
        await run(create(), {
          command: 'get-widget-photo',
          outputPath: join(dir, 'new/a.png'),
        })
      ).failed
    ).toBe(false);
    expect([readFileSync(join(dir, 'new/a.md'), 'utf8'), readFileSync(join(dir, 'new/a.png'), 'utf8')]).toEqual(['new text', 'new bytes']);
  });

  it('does not write through a link, also when the target of the link does not exist', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'target.md'), 'my own notes');
    symlinkSync(join(dir, 'target.md'), join(dir, 'link.md'));
    symlinkSync(join(dir, 'missing.md'), join(dir, 'dangling.md'));
    expect(
      (
        await run(create(), {
          command: 'convert-widget',
          outputPath: join(dir, 'link.md'),
        })
      ).text
    ).toContain('code: file_exists');
    expect(
      (
        await run(create(), {
          command: 'convert-widget',
          outputPath: join(dir, 'dangling.md'),
        })
      ).text
    ).toContain('code: file_exists');
    expect(readFileSync(join(dir, 'target.md'), 'utf8')).toBe('my own notes');
    expect([existsSync(join(dir, 'missing.md')), lstatSync(join(dir, 'link.md')).isSymbolicLink()]).toEqual([false, true]);
  });

  it('gives the path to one of ten calls at the same time, and refuses the nine others', async () => {
    const path = join(scratch(), 'one.md');
    const answers = await Promise.all(Array.from({ length: 10 }, (_, i) => run(create(), { command: 'convert-widget', outputPath: path }, `text ${i}`)));
    const winner = answers.findIndex((answer) => !answer.failed);
    expect(answers.filter((answer) => answer.text.includes('code: file_exists')).length).toBe(9);
    expect(readFileSync(path, 'utf8')).toBe(`text ${winner}`);
  });

  it('refuses a folder', async () => {
    const dir = scratch();
    mkdirSync(join(dir, 'reports'));
    expect(
      (
        await run(create(), {
          command: 'convert-widget',
          outputPath: join(dir, 'reports'),
        })
      ).failed
    ).toBe(true);
  });
});

describe('outputPath over MCP when the disk is full', () => {
  it('gives the error of the disk and leaves no empty file, so the same call can run again', async () => {
    const dir = scratch();
    const full: Files = {
      ...createNodeFileSystem(),
      writeText: async () => ({
        ok: false,
        error: {
          type: 'io_failed',
          message: 'ENOSPC: no space left on device',
        },
      }),
    };
    const { failed, text } = await run(full, {
      command: 'convert-widget',
      outputPath: join(dir, 'a.md'),
    });
    expect(failed).toBe(true);
    expect(text).toContain('ENOSPC: no space left on device');
    expect(readdirSync(dir)).toEqual([]);
  });

  it('gives the error of a folder that cannot be made', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'file'), '');
    const { failed, text } = await run(createNodeFileSystem(), {
      command: 'convert-widget',
      outputPath: join(dir, 'file/a.md'),
    });
    expect(failed).toBe(true);
    expect(text).toContain('code: write_failed');
  });
});

describe('--output-path on the command line', () => {
  const onCli = async (fs: Files, text: string, outputPath: string): Promise<boolean> => {
    const commandPackage = fakeCommandPackage(registryOf(text));
    const command = commandPackage.registry['convert-widget'];
    if (command === undefined) return false;
    const request = {
      name: 'convert-widget',
      command,
      params: {},
      surface: 'cli' as const,
      ...(outputPath === undefined ? {} : { outputPath }),
    };
    return (await runRegistryCommand({ graph: fakeGraphClient(), fs, commandPackage }, request)).ok;
  };

  it('replaces the file, as before', async () => {
    const fs = createFileSystemFake();
    fs.seed('/work/a.md', 'old text');
    expect(await onCli(fs, 'new text', '/work/a.md')).toBe(true);
    expect(fs.snapshot('/work/a.md')).toBe('new text');
  });
});
