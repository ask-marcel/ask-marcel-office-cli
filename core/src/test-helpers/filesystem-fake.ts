import { err, ok } from '../domain/result.ts';
import type { AtomicFileWrites, FileExistence, FileSystem } from '../use-cases/ports/filesystem.ts';

export type FileSystemFake = FileSystem &
  AtomicFileWrites &
  FileExistence & {
    readonly seed: (path: string, content: string) => void;
    readonly seedBytes: (path: string, bytes: Uint8Array) => void;
    readonly snapshot: (path: string) => string | undefined;
    readonly snapshotBytes: (path: string) => Uint8Array | undefined;
    readonly snapshotMode: (path: string) => number | undefined;
    readonly has: (path: string) => boolean;
  };

export const createFileSystemFake = (): FileSystemFake => {
  const store = new Map<string, string>();
  const bytesStore = new Map<string, Uint8Array>();
  const modes = new Map<string, number>();

  return {
    readJson: async <T>(path: string) => {
      const raw = store.get(path);
      if (raw === undefined) return err({ type: 'not_found' });
      try {
        return ok(JSON.parse(raw) as T);
      } catch (e) {
        return err({ type: 'parse_failed', message: e instanceof Error ? e.message : String(e) });
      }
    },
    readBytes: async (path) => {
      const bytes = bytesStore.get(path);
      if (bytes !== undefined) return ok(bytes);
      const text = store.get(path);
      if (text !== undefined) return ok(new TextEncoder().encode(text));
      return err({ type: 'not_found' });
    },
    // The fake holds files only, so anything stored is a file.
    exists: async (path) => ok(store.has(path) || bytesStore.has(path)),
    writeText: async (path, content) => {
      store.set(path, content);
      bytesStore.delete(path);
      return ok(undefined);
    },
    // The atomic pair behaves like a plain write and an exclusive create: the
    // fake has no concurrency to guard against, only the outcome to record.
    writeTextAtomic: async (path, content, mode) => {
      store.set(path, content);
      bytesStore.delete(path);
      modes.set(path, mode);
      return ok(undefined);
    },
    createExclusive: async (path, content, mode) => {
      if (store.has(path) || bytesStore.has(path)) return err({ type: 'already_exists' });
      store.set(path, content);
      modes.set(path, mode);
      return ok(undefined);
    },
    // The fake disk is never full, so its room saves nothing that the atomic write could not.
    holdRoom: async () => ok({ save: async () => err({ type: 'io_failed', message: 'the fake holds no room' }), release: async () => undefined }),
    deleteLeftTemps: async () => undefined,
    writeBytes: async (path, bytes) => {
      bytesStore.set(path, bytes);
      store.delete(path);
      return ok(undefined);
    },
    chmod: async (path, mode) => {
      if (!store.has(path) && !bytesStore.has(path)) return err({ type: 'io_failed', message: `ENOENT: chmod target missing: ${path}` });
      modes.set(path, mode);
      return ok(undefined);
    },
    deleteIfExists: async (path) => {
      store.delete(path);
      bytesStore.delete(path);
      return ok(undefined);
    },
    // directories aren't modeled (the fake is flat),
    // so wipe every key that has `path/` as a prefix to approximate a
    // recursive delete. Returns ok regardless — matches port contract.
    deleteDirIfExists: async (path) => {
      const prefix = path.endsWith('/') ? path : `${path}/`;
      for (const key of [...store.keys()]) {
        if (key === path || key.startsWith(prefix)) store.delete(key);
      }
      for (const key of [...bytesStore.keys()]) {
        if (key === path || key.startsWith(prefix)) bytesStore.delete(key);
      }
      return ok(undefined);
    },
    seed: (path, content) => {
      store.set(path, content);
    },
    seedBytes: (path, bytes) => {
      bytesStore.set(path, bytes);
    },
    snapshot: (path) => store.get(path),
    snapshotBytes: (path) => bytesStore.get(path),
    snapshotMode: (path) => modes.get(path),
    has: (path) => store.has(path) || bytesStore.has(path),
  };
};
