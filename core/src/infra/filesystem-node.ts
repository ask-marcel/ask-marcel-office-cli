/*
 * Node.js filesystem adapter — atelier rule-20 quarantine.
 *
 * This is the ONLY file under `src/**` that may import `node:fs/promises`.
 * It exists so the published `dist/cli.js` and `dist/index.js` artifacts can
 * run under plain Node (e.g., when a user installs via `npm i -g`), where
 * `Bun.file` and `Bun.write` are not available.
 *
 * The composition root (`src/composition/build-deps.ts`) selects between
 * this adapter and `filesystem-bun.ts` at runtime based on whether the
 * `Bun` global is defined. All other production code consumes the
 * `FileSystem` port (`src/use-cases/ports/filesystem.ts`) — they never see
 * either runtime directly.
 */

import { randomBytes } from 'node:crypto';
import { chmod, link, lstat, mkdir, open, readdir, readFile, rename, rm, stat, unlink, writeFile } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { formatError } from '../domain/utilities/format-error.ts';
import { err, ok } from '../domain/result.ts';
import type { Result } from '../domain/result.ts';
import type { Stats } from 'node:fs';
import type {
  AtomicFileWrites,
  FileExistence,
  FileInfo,
  FileStat,
  FileSystem,
  FileSystemError,
  FolderListing,
  FolderSize,
  HeldRoom,
  NewFileClaims,
  NewFileLinks,
} from '../use-cases/ports/filesystem.ts';
import { renameWithRetry } from './rename-with-retry.ts';

const isNodeError = (e: unknown): e is NodeJS.ErrnoException => e instanceof Error && 'code' in e;

// Creates `path`, which must not exist, with `mode` set at creation, writes
// `content` and flushes it to disk before closing. On a full disk the file is made and
// its content is not: this call made it, so this call removes it.
const writeNewFile = async (path: string, content: string | Uint8Array, mode: number): Promise<void> => {
  const handle = await open(path, 'wx', mode);
  try {
    await handle.writeFile(content, 'utf-8');
    await handle.sync();
  } catch (e) {
    await removeTemp(path);
    throw e;
  } finally {
    await handle.close();
  }
};

// The token cache's writes (AtomicFileWrites). Bun has neither a rename nor an
// exclusive create, so the Bun adapter delegates to these two.
export const writeTextAtomic: AtomicFileWrites['writeTextAtomic'] = async (path, content, mode) => {
  const temp = join(dirname(path), `.${basename(path)}.${crypto.randomUUID()}.tmp`);
  try {
    await mkdir(dirname(path), { recursive: true });
    await writeNewFile(temp, content, mode);
    await renameWithRetry(rename, temp, path);
    return ok(undefined);
  } catch (e) {
    await removeTemp(temp);
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

// The cleanup of a failed write never throws: under Bun on Linux, `rm` of a path
// below a file throws EFAULT even with `force`, and the write error must stay the answer.
const removeTemp = async (temp: string): Promise<void> => {
  try {
    await rm(temp, { force: true });
  } catch {
    // Nothing to clean: the temp file was never made.
  }
};

// Over the bytes that are there, so a full disk does not stop it. The file is cut
// after the write: to cut it first would give its room away.
const writeOver = async (path: string, content: string): Promise<void> => {
  const handle = await open(path, 'r+');
  try {
    await handle.writeFile(content, 'utf-8');
    await handle.truncate(Buffer.byteLength(content));
    await handle.sync();
  } finally {
    await handle.close();
  }
};

// A disk may write over a file in a new place, and then the write can fail. Then the
// held file is removed first, and a normal write can take its room.
const saveInHeld = async (held: string, path: string, content: string, mode: number): Promise<Result<void, FileSystemError>> => {
  try {
    await writeOver(held, content);
    await renameWithRetry(rename, held, path);
    return ok(undefined);
  } catch {
    await removeTemp(held);
    return writeTextAtomic(path, content, mode);
  }
};

// Random bytes, because a disk that compresses would hold no room for zeros.
// Exported for the Bun adapter, which delegates to it.
export const holdRoom: AtomicFileWrites['holdRoom'] = async (path, bytes, mode) => {
  const held = join(dirname(path), `.${basename(path)}.${crypto.randomUUID()}.room.tmp`);
  const room: HeldRoom = { save: async (content) => saveInHeld(held, path, content, mode), release: async () => removeTemp(held) };
  try {
    await mkdir(dirname(path), { recursive: true });
    await writeNewFile(held, randomBytes(bytes), mode);
    return ok(room);
  } catch (e) {
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

const isOlder = async (path: string, ms: number): Promise<boolean> => {
  try {
    return Date.now() - (await stat(path)).mtimeMs > ms;
  } catch {
    return false;
  }
};

// Exported for the Bun adapter, which delegates to it.
export const deleteLeftTemps: AtomicFileWrites['deleteLeftTemps'] = async (path, olderThanMs) => {
  const listed = await listFolder(dirname(path));
  const names = listed.ok ? listed.value.filter((name) => name.startsWith(`.${basename(path)}.`) && name.endsWith('.tmp')) : [];
  for (const name of names) {
    const left = join(dirname(path), name);
    if (olderThanMs === undefined || (await isOlder(left, olderThanMs))) await removeTemp(left);
  }
};

// An exclusive open makes the file empty, and its content comes after. Another
// process could read it in between, take it for the lock of a crash, and remove
// it. So the file is written under another name first, and a hard link gives it
// its name with the content in it, only when nothing is there. A disk with no
// hard links (FAT) answers `failed`, and the exclusive open is the way there.
const createByLink = async (path: string, content: string, mode: number): Promise<'created' | 'exists' | 'failed'> => {
  const temp = join(dirname(path), `.${basename(path)}.${crypto.randomUUID()}.tmp`);
  try {
    // A waiter asks many times, so a file that is there costs no write.
    if (await isThere(path)) return 'exists';
    await writeNewFile(temp, content, mode);
    await link(temp, path);
    return 'created';
  } catch (e) {
    return isNodeError(e) && e.code === 'EEXIST' ? 'exists' : 'failed';
  } finally {
    await removeTemp(temp);
  }
};

const isThere = async (path: string): Promise<boolean> => {
  try {
    await stat(path);
    return true;
  } catch {
    return false;
  }
};

// Only the exclusive open's EEXIST means "already there": `mkdir -p` also
// answers EEXIST when a regular file sits where the folder should be, and
// reading that as a held lock would make a caller wait on a lock nobody holds.
export const createExclusive: AtomicFileWrites['createExclusive'] = async (path, content, mode) => {
  try {
    await mkdir(dirname(path), { recursive: true });
  } catch (e) {
    return err({ type: 'io_failed', message: formatError(e) });
  }
  const linked = await createByLink(path, content, mode);
  if (linked === 'exists') return err({ type: 'already_exists' });
  if (linked === 'created') return ok(undefined);
  try {
    await writeNewFile(path, content, mode);
    return ok(undefined);
  } catch (e) {
    if (isNodeError(e) && e.code === 'EEXIST') return err({ type: 'already_exists' });
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

// On Windows an exclusive open goes through a link whose target is missing and
// makes that target; on Linux and macOS it answers EEXIST. So a link is looked
// for first. An error here is for the open to report.
const isLink = async (path: string): Promise<boolean> => {
  try {
    return (await lstat(path)).isSymbolicLink();
  } catch {
    return false;
  }
};

// No flush to disk: some network folders refuse it, and an empty file has no
// content to lose. Exported for the Bun adapter, which delegates to it.
export const claimNew: NewFileClaims['claimNew'] = async (path) => {
  try {
    await mkdir(dirname(path), { recursive: true });
  } catch (e) {
    return err({ type: 'io_failed', message: formatError(e) });
  }
  if (await isLink(path)) return err({ type: 'already_exists' });
  try {
    await (await open(path, 'wx')).close();
    return ok(undefined);
  } catch (e) {
    if (isNodeError(e) && e.code === 'EEXIST') return err({ type: 'already_exists' });
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

const tempBeside: NewFileLinks['tempBeside'] = (path) => join(dirname(path), `.${crypto.randomUUID()}.tmp`);

// Exported for the Bun adapter, which delegates to it.
export const linkNew: NewFileLinks['linkNew'] = async (temp, path) => {
  try {
    await link(temp, path);
    return ok(undefined);
  } catch (e) {
    if (isNodeError(e) && e.code === 'EEXIST') return err({ type: 'already_exists' });
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

// A stat, never a read. ENOTDIR (a file where a folder of the path should be)
// means nothing is there. Exported for the Bun adapter, which delegates to it.
export const exists: FileExistence['exists'] = async (path) => {
  try {
    return ok((await stat(path)).isFile());
  } catch (e) {
    if (isNodeError(e) && (e.code === 'ENOENT' || e.code === 'ENOTDIR')) return ok(false);
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

const kindOf = (entry: Stats): FileInfo['kind'] => {
  if (entry.isFile()) return 'file';
  return entry.isDirectory() ? 'folder' : 'other';
};

// A stat, never a read: the kind and the size of what is at the path. Like
// `exists`, ENOTDIR means nothing is there. Exported for the Bun adapter.
export const statPath: FileStat['stat'] = async (path) => {
  try {
    const entry = await stat(path);
    return ok({ kind: kindOf(entry), size: entry.size });
  } catch (e) {
    if (isNodeError(e) && (e.code === 'ENOENT' || e.code === 'ENOTDIR')) return err({ type: 'not_found' });
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

// The entry names of a folder; a folder that is not there has none. Exported for the Bun adapter.
export const listFolder: FolderListing['list'] = async (folder) => {
  try {
    return ok(await readdir(folder));
  } catch (e) {
    if (isNodeError(e) && e.code === 'ENOENT') return ok([]);
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

const bytesBelow = async (folder: string): Promise<number> => {
  let bytes = 0;
  for (const entry of await readdir(folder, { withFileTypes: true })) {
    const path = join(folder, entry.name);
    if (entry.isDirectory()) bytes += await bytesBelow(path);
    if (entry.isFile()) bytes += (await lstat(path)).size;
  }
  return bytes;
};

// Exported for the Bun adapter.
export const sizeOfFolder: FolderSize['sizeOf'] = async (folder) => {
  try {
    return ok(await bytesBelow(folder));
  } catch (e) {
    return err({ type: 'io_failed', message: formatError(e) });
  }
};

export const createNodeFileSystem = (): FileSystem & AtomicFileWrites & FileExistence & FileStat & FolderListing & FolderSize & NewFileClaims => ({
  sizeOf: sizeOfFolder,
  claimNew,
  links: { tempBeside, linkNew },
  writeTextAtomic,
  holdRoom,
  deleteLeftTemps,
  list: listFolder,
  createExclusive,
  exists,
  stat: statPath,
  readJson: async <T>(path: string) => {
    let raw: string;
    try {
      raw = await readFile(path, 'utf-8');
    } catch (e) {
      if (isNodeError(e) && e.code === 'ENOENT') return err({ type: 'not_found' });
      return err({ type: 'io_failed', message: formatError(e) });
    }
    try {
      return ok(JSON.parse(raw) as T);
    } catch (e) {
      return err({ type: 'parse_failed', message: formatError(e) });
    }
  },
  readBytes: async (path) => {
    try {
      return ok(new Uint8Array(await readFile(path)));
    } catch (e) {
      if (isNodeError(e) && e.code === 'ENOENT') return err({ type: 'not_found' });
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  writeText: async (path, content) => {
    try {
      await mkdir(dirname(path), { recursive: true });
      await writeFile(path, content, 'utf-8');
      return ok(undefined);
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  writeBytes: async (path, bytes) => {
    try {
      await mkdir(dirname(path), { recursive: true });
      await writeFile(path, bytes);
      return ok(undefined);
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  chmod: async (path, mode) => {
    try {
      await chmod(path, mode);
      return ok(undefined);
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  deleteIfExists: async (path) => {
    try {
      await unlink(path);
      return ok(undefined);
    } catch (e) {
      if (isNodeError(e) && e.code === 'ENOENT') return ok(undefined);
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  // wipe the Playwright persistent browser
  // profile during `logout`. Best-effort recursive delete — returns ok
  // even when the directory does not exist (port contract).
  deleteDirIfExists: async (path) => {
    try {
      await rm(path, { recursive: true, force: true });
      return ok(undefined);
    } catch (e) {
      if (isNodeError(e) && e.code === 'ENOENT') return ok(undefined);
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
});
