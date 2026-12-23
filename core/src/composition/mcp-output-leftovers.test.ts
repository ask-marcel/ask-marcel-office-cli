import { afterEach, describe, expect, it } from 'bun:test';
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ok } from '../domain/result.ts';
import type { Result } from '../domain/result.ts';
import { createBunFileSystem } from '../infra/filesystem-bun.ts';
import { createNodeFileSystem } from '../infra/filesystem-node.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import type { NewFileTarget } from '../use-cases/commands/new-files-only.ts';
import { newFilesOnly } from '../use-cases/commands/new-files-only.ts';
import type { RunRegistryCommandFailure } from './run-registry-command.ts';
import { runRegistryCommand } from './run-registry-command.ts';

/*
 * What a call over MCP leaves on the disk when it does not end well. A kill
 * between the claim of the name and the write left an empty file, and the next
 * try was refused for it. A file that could not be taken back was not named, and
 * the error said "No file was written" (review, 2026-12-23).
 */

const dirs: Array<string> = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'mcp-leftovers-'));
  dirs.push(dir);
  return dir;
};
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

const ADAPTERS: ReadonlyArray<readonly [string, () => ReturnType<typeof createNodeFileSystem>]> = [
  ['the Node adapter', createNodeFileSystem],
  ['the Bun adapter', createBunFileSystem],
];
const KILLED = new Error('killed');

const save = async (fs: NewFileTarget & ReturnType<typeof createNodeFileSystem>, outputDir: string, images: number): Promise<Result<unknown, RunRegistryCommandFailure>> => {
  const media = Array.from({ length: images }, (_, i) => ({ path: `${i}.png`, base64: 'QUJD' }));
  const command = { ...fakeCommand({ producesMedia: true }), execute: async () => ok({ count: images, media }) };
  const commandPackage = fakeCommandPackage({ registry: { 'get-widget-images': command } });
  return runRegistryCommand(
    { graph: fakeGraphClient(), fs, outputs: () => newFilesOnly(fs), commandPackage },
    { name: 'get-widget-images', command, params: {}, outputDir, surface: 'mcp' }
  );
};

describe.each(ADAPTERS)('a new file over MCP, on %s', (_name, create) => {
  it('is not at its name when the program is killed before its content is written', async () => {
    const path = join(scratch(), 'a.md');
    const killed = newFilesOnly({
      ...create(),
      writeText: async () => {
        throw KILLED;
      },
    });
    await expect(killed.writeText(path, 'text')).rejects.toBe(KILLED);
    expect(existsSync(path)).toBe(false);
    expect(await newFilesOnly(create()).writeText(path, 'text')).toEqual({ ok: true, value: undefined });
    expect(readFileSync(path, 'utf8')).toBe('text');
  });

  it('comes to its name in one step, and leaves no other file', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'mine.md'), 'my own notes');
    symlinkSync(join(dir, 'missing'), join(dir, 'link.md'));
    const writes = newFilesOnly(create());
    expect(await writes.writeText(join(dir, 'mine.md'), 'text')).toEqual({ ok: false, error: { type: 'already_exists' } });
    expect(await writes.writeText(join(dir, 'link.md'), 'text')).toEqual({ ok: false, error: { type: 'already_exists' } });
    expect((await writes.writeBytes(join(dir, 'a.png'), new Uint8Array([1, 2]))).ok).toBe(true);
    expect(readdirSync(dir).toSorted((a, b) => a.localeCompare(b))).toEqual(['a.png', 'link.md', 'mine.md']);
    expect(readFileSync(join(dir, 'mine.md'), 'utf8')).toBe('my own notes');
  });

  it('gets no name when the file with its content is gone', async () => {
    const dir = scratch();
    const linked = await create().links.linkNew(join(dir, 'gone.tmp'), join(dir, 'a.md'));
    expect(linked.ok ? 'linked' : linked.error.type).toBe('io_failed');
    expect(readdirSync(dir)).toEqual([]);
  });

  it('is written in two steps on a disk that has no hard links', async () => {
    const dir = scratch();
    const fs = create();
    const linkNew: typeof fs.links.linkNew = async () => ({ ok: false, error: { type: 'io_failed', message: 'EPERM' } });
    const noLinks = { ...fs, links: { ...fs.links, linkNew } };
    expect((await newFilesOnly(noLinks).writeText(join(dir, 'a.md'), 'text')).ok).toBe(true);
    expect((await newFilesOnly(noLinks).writeText(join(dir, 'a.md'), 'other')).ok).toBe(false);
    expect([readdirSync(dir), readFileSync(join(dir, 'a.md'), 'utf8')]).toEqual([['a.md'], 'text']);
  });
});

describe('files that cannot be taken back', () => {
  const stuck = (name: string): ReturnType<typeof createNodeFileSystem> => {
    const fs = createNodeFileSystem();
    return { ...fs, deleteIfExists: async (path) => (path.endsWith(name) ? { ok: false, error: { type: 'io_failed', message: 'EBUSY' } } : fs.deleteIfExists(path)) };
  };
  const failureOf = async (fs: ReturnType<typeof createNodeFileSystem>, dir: string, images: number): Promise<string> => {
    const result = await save(fs, dir, images);
    return result.ok ? 'saved' : result.error.message;
  };

  it('are named in the error, which does not say that no file was written', async () => {
    const dir = scratch();
    writeFileSync(join(dir, '1.png'), 'my own picture');
    const message = await failureOf(stuck('0.png'), dir, 2);
    expect(message).toContain('1.png is there already, and over MCP a command never replaces a file. Give a new folder.');
    expect(message).toEndWith(`This call wrote files that it could not remove. Delete them: \`${dir}/0.png\`.`);
    expect(message).not.toContain('No file was written');
  });

  it('are ten names at most, and a number for the others', async () => {
    const dir = scratch();
    writeFileSync(join(dir, '12.png'), 'my own picture');
    const message = await failureOf(stuck('.png'), dir, 13);
    expect(message).toEndWith('` and 2 more.');
    expect(message.split('.png`').length - 1).toBe(10);
  });

  it('are named in a good answer too, when a temporary file stays', async () => {
    const dir = scratch();
    const result = await save(stuck('.tmp'), dir, 1);
    const temp = readdirSync(dir).find((name) => name.endsWith('.tmp')) ?? 'no temporary file';
    expect(result).toMatchObject({
      ok: true,
      value: { count: 1, warning: `The files are saved, but this call could not remove its temporary files. Delete them: \`${join(dir, temp)}\`.` },
    });
  });

  it('are not in a good answer when there are none', async () => {
    const result = await save(createNodeFileSystem(), scratch(), 1);
    expect(result.ok ? Object.keys(result.value as object) : []).toEqual(['count', 'media']);
  });

  it('are not mentioned when each file was taken back', async () => {
    const dir = scratch();
    writeFileSync(join(dir, '1.png'), 'my own picture');
    expect(await failureOf(createNodeFileSystem(), dir, 2)).toContain('No file was written. Give a new folder.');
    expect(readdirSync(dir)).toEqual(['1.png']);
  });
});
