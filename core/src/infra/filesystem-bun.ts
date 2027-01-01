import { dirname, join } from 'node:path';
import { formatError } from '../domain/utilities/format-error.ts';
import { err, ok } from '../domain/result.ts';
import type { AtomicFileWrites, FileExistence, FileStat, FileSystem, FolderListing, FolderSize, NewFileClaims } from '../use-cases/ports/filesystem.ts';

const isMissingError = (e: unknown): boolean => e instanceof Error && (e as { code?: string }).code === 'ENOENT';

export const createBunFileSystem = (): FileSystem & AtomicFileWrites & FileExistence & FileStat & FolderListing & FolderSize & NewFileClaims => ({
  // Bun has neither a rename nor an exclusive create; both live on node:fs, so
  // these delegate to the Node adapter, lazily (the same Rule-20 boundary
  // exception as chmod and the recursive delete below).
  writeTextAtomic: async (path, content, mode) => (await import('./filesystem-node.ts')).writeTextAtomic(path, content, mode),
  createExclusive: async (path, content, mode) => (await import('./filesystem-node.ts')).createExclusive(path, content, mode),
  holdRoom: async (path, bytes, mode) => (await import('./filesystem-node.ts')).holdRoom(path, bytes, mode),
  deleteLeftTemps: async (path, olderThanMs) => (await import('./filesystem-node.ts')).deleteLeftTemps(path, olderThanMs),
  claimNew: async (path) => (await import('./filesystem-node.ts')).claimNew(path),
  links: {
    tempBeside: (path) => join(dirname(path), `.${crypto.randomUUID()}.tmp`),
    linkNew: async (temp, path) => (await import('./filesystem-node.ts')).linkNew(temp, path),
  },
  // Bun.file().exists() says true for a named pipe and throws on a NUL byte, so
  // the existence check delegates to the Node adapter's stat, lazily: both
  // adapters then give one answer for one path.
  exists: async (path) => (await import('./filesystem-node.ts')).exists(path),
  // Bun.file() has no folder kind, so the stat delegates to the Node adapter too.
  stat: async (path) => (await import('./filesystem-node.ts')).statPath(path),
  // Bun has no folder listing of its own, so it delegates to the Node adapter too.
  list: async (folder) => (await import('./filesystem-node.ts')).listFolder(folder),
  sizeOf: async (folder) => (await import('./filesystem-node.ts')).sizeOfFolder(folder),
  readJson: async <T>(path: string) => {
    // `Bun.file()` and `exists()` throw on a path the runtime refuses (a NUL
    // byte): that is an io_failed. Only a body that is not JSON is a parse_failed.
    try {
      const file = Bun.file(path);
      if (!(await file.exists())) return err({ type: 'not_found' });
      return await file.json().then(
        (value: unknown) => ok(value as T),
        (e: unknown) => err({ type: 'parse_failed', message: formatError(e) })
      );
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  readBytes: async (path) => {
    // The lookup is inside the try: `exists()` throws on a path the runtime
    // refuses (a NUL byte), which is an io_failed like any other.
    try {
      const file = Bun.file(path);
      // `exists()` is false for directories too — a directory path reports
      // not_found rather than reaching `bytes()` (matches "not a readable file").
      if (!(await file.exists())) return err({ type: 'not_found' });
      return ok(await file.bytes());
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  writeText: async (path, content) => {
    try {
      await Bun.write(path, content);
      return ok(undefined);
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  writeBytes: async (path, bytes) => {
    try {
      await Bun.write(path, bytes);
      return ok(undefined);
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  deleteIfExists: async (path) => {
    try {
      await Bun.file(path).delete();
      return ok(undefined);
    } catch (e) {
      if (isMissingError(e)) return ok(undefined);
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  // Bun has no native chmod primitive — the permission-bits call lives on
  // fs/promises, lazy-imported here (same Rule-20 boundary exception as the
  // recursive delete below).
  chmod: async (path, mode) => {
    try {
      const { chmod } = await import('node:fs/promises');
      await chmod(path, mode);
      return ok(undefined);
    } catch (e) {
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
  // wipe the Playwright persistent browser
  // profile during `logout`. Bun.file is per-file only; the recursive
  // variant lives on fs/promises so we lazy-import it here. Best-effort
  // — returns ok even when the directory does not exist (port contract).
  deleteDirIfExists: async (path) => {
    try {
      const { rm } = await import('node:fs/promises');
      await rm(path, { recursive: true, force: true });
      return ok(undefined);
    } catch (e) {
      if (isMissingError(e)) return ok(undefined);
      return err({ type: 'io_failed', message: formatError(e) });
    }
  },
});
