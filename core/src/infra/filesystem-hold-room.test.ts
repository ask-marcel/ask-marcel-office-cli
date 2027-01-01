import { afterEach, describe, expect, it } from 'bun:test';
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, symlinkSync, utimesSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { AtomicFileWrites, HeldRoom } from '../use-cases/ports/filesystem.ts';
import { createBunFileSystem } from './filesystem-bun.ts';
import { createNodeFileSystem } from './filesystem-node.ts';

// The room that is held before a save which must not fail: the new sign-in, after
// Microsoft took the old refresh token.

const ADAPTERS: ReadonlyArray<readonly [string, () => AtomicFileWrites]> = [
  ['Node', createNodeFileSystem],
  ['Bun', createBunFileSystem],
];
const heldIn = (dir: string): string => join(dir, readdirSync(dir).find((name) => name.endsWith('.room.tmp')) ?? 'no held file');
const itOnPosix = it.skipIf(process.platform === 'win32');

const dirs: string[] = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'hold-room-'));
  dirs.push(dir);
  return dir;
};
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

describe.each(ADAPTERS)('%s: room held for a save', (_name, create) => {
  const holdIn = async (dir: string): Promise<HeldRoom> => {
    const held = await create().holdRoom(join(dir, 'token-cache.json'), 5000, 0o600);
    if (!held.ok) throw new Error('no room was held');
    return held.value;
  };

  it('fills a file of the asked size beside the path, and leaves the path as it is', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'token-cache.json'), 'old');
    await holdIn(dir);
    expect(statSync(heldIn(dir)).size).toBe(5000);
    expect(readFileSync(join(dir, 'token-cache.json'), 'utf8')).toBe('old');
  });

  it('fills it with bytes that a disk cannot make smaller', async () => {
    const dir = scratch();
    await holdIn(dir);
    expect(Bun.gzipSync(readFileSync(heldIn(dir))).length).toBeGreaterThan(4900);
  });

  it('saves the exact content, and leaves no file beside it', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'token-cache.json'), 'old');
    const room = await holdIn(dir);
    expect(await room.save('{"name":"Zoë"}')).toEqual({ ok: true, value: undefined });
    await room.release();
    expect(readFileSync(join(dir, 'token-cache.json'), 'utf8')).toBe('{"name":"Zoë"}');
    expect(readdirSync(dir)).toEqual(['token-cache.json']);
  });

  itOnPosix('saves in the held file itself, which takes no new room, for its owner only', async () => {
    const dir = scratch();
    const room = await holdIn(dir);
    const held = statSync(heldIn(dir));
    expect(held.mode & 0o777).toBe(0o600);
    await room.save('{}');
    const saved = statSync(join(dir, 'token-cache.json'));
    expect(saved.ino).toBe(held.ino);
    expect(saved.mode & 0o777).toBe(0o600);
  });

  itOnPosix('saves with a normal write, for its owner only, when the held file cannot be used', async () => {
    const dir = scratch();
    const room = await holdIn(dir);
    rmSync(heldIn(dir));
    expect((await room.save('{"a":1}')).ok).toBe(true);
    expect(readFileSync(join(dir, 'token-cache.json'), 'utf8')).toBe('{"a":1}');
    expect(statSync(join(dir, 'token-cache.json')).mode & 0o777).toBe(0o600);
  });

  it('reports a save that fails in both ways, and leaves no file beside the path', async () => {
    const dir = scratch();
    const room = await holdIn(dir);
    // A folder where the file should go: each rename is refused.
    mkdirSync(join(dir, 'token-cache.json'));
    expect(await room.save('{}')).toMatchObject({ ok: false, error: { type: 'io_failed' } });
    expect(readdirSync(dir)).toEqual(['token-cache.json']);
  });

  it('gives the room back when nothing was saved', async () => {
    const dir = scratch();
    await (await holdIn(dir)).release();
    expect(readdirSync(dir)).toEqual([]);
  });

  it('gives each hold a file of its own, so the end of one does not touch the other', async () => {
    const dir = scratch();
    const first = await holdIn(dir);
    const firstFile = heldIn(dir);
    const second = await holdIn(dir);
    await first.save('{"of":"the first"}');
    await first.release();
    expect(readFileSync(join(dir, 'token-cache.json'), 'utf8')).toBe('{"of":"the first"}');
    expect(heldIn(dir)).not.toBe(firstFile);
    expect(statSync(heldIn(dir)).size).toBe(5000);
    await second.save('{"of":"the second"}');
    expect(readFileSync(join(dir, 'token-cache.json'), 'utf8')).toBe('{"of":"the second"}');
    expect(readdirSync(dir)).toEqual(['token-cache.json']);
  });

  it('makes the folder for a first sign-in', async () => {
    const dir = join(scratch(), '.ask-marcel');
    await holdIn(dir);
    expect(existsSync(heldIn(dir))).toBe(true);
  });

  it('says that there is no room when the file cannot be made', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'blocker'), 'a file where a folder should be');
    const held = await create().holdRoom(join(dir, 'blocker', 'token-cache.json'), 10, 0o600);
    expect(held).toMatchObject({ ok: false, error: { type: 'io_failed', message: expect.stringMatching(/\w/) } });
  });
});

describe.each(ADAPTERS)('%s: temp files that a killed process left', (_name, create) => {
  const OTHERS = ['.other.json.1.tmp', '.token-cache.json.keep', 'token-cache.json', 'token-cache.json.lock'];
  const LEFT = ['.token-cache.json.1.room.tmp', '.token-cache.json.2.tmp'];
  const folderWith = (names: ReadonlyArray<string>): string => {
    const dir = scratch();
    for (const name of names) writeFileSync(join(dir, name), 'x');
    return dir;
  };

  it('deletes them all, and nothing else', async () => {
    const dir = folderWith([...OTHERS, ...LEFT]);
    await create().deleteLeftTemps(join(dir, 'token-cache.json'));
    expect(new Set(readdirSync(dir))).toEqual(new Set(OTHERS));
  });

  it('deletes only the old ones when a time is given', async () => {
    const dir = folderWith(LEFT);
    const tenMinutesAgo = Date.now() / 1000 - 600;
    utimesSync(join(dir, LEFT[0] ?? ''), tenMinutesAgo, tenMinutesAgo);
    await create().deleteLeftTemps(join(dir, 'token-cache.json'), 420_000);
    expect(readdirSync(dir)).toEqual([LEFT[1] ?? '']);
  });

  it.skipIf(process.platform === 'win32')('leaves a link to nothing, whose age is not known', async () => {
    const dir = scratch();
    symlinkSync(join(dir, 'gone'), join(dir, LEFT[0] ?? ''));
    await create().deleteLeftTemps(join(dir, 'token-cache.json'), 420_000);
    expect(readdirSync(dir)).toEqual([LEFT[0] ?? '']);
  });

  it('is no error when the folder is not there', async () => {
    expect(await create().deleteLeftTemps(join(scratch(), 'none', 'token-cache.json'))).toBeUndefined();
  });

  // On a full disk the lock file was made, and its content was not. Here the content itself cannot be written.
  it('leaves no empty lock when its content cannot be written', async () => {
    const dir = scratch();
    const made = await create().createExclusive(join(dir, 'token-cache.json.lock'), undefined as unknown as string, 0o600);
    expect(made).toMatchObject({ ok: false, error: { type: 'io_failed' } });
    expect(readdirSync(dir)).toEqual([]);
  });
});
