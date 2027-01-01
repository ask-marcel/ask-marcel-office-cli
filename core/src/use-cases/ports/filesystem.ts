import type { Result } from '../../domain/result.ts';

export type FileSystemError = { type: 'not_found' } | { type: 'parse_failed'; message: string } | { type: 'io_failed'; message: string };

export type FileSystem = {
  readonly readJson: <T>(path: string) => Promise<Result<T, FileSystemError>>;
  /**
   * Read a file's raw bytes. Used by `convert-local-file-to-markdown` to feed a local
   * document into the same conversion dispatch the Graph-backed commands use.
   */
  readonly readBytes: (path: string) => Promise<Result<Uint8Array, FileSystemError>>;
  readonly writeText: (path: string, content: string) => Promise<Result<void, FileSystemError>>;
  readonly writeBytes: (path: string, bytes: Uint8Array) => Promise<Result<void, FileSystemError>>;
  /**
   * Restrict a file's permission bits (e.g. 0o600 on the token cache so
   * other local users cannot read cached secrets — ).
   */
  readonly chmod: (path: string, mode: number) => Promise<Result<void, FileSystemError>>;
  readonly deleteIfExists: (path: string) => Promise<Result<void, FileSystemError>>;
  /**
   * Recursively delete a directory (and all its contents). Used by `logout`
   * to wipe the Playwright persistent browser profile so stale auth cookies
   * don't survive across login attempts. Returns ok even when the
   * directory does not exist — semantics mirror `deleteIfExists`.
   */
  readonly deleteDirIfExists: (path: string) => Promise<Result<void, FileSystemError>>;
};

/**
 * Whether a file is at a path, from its folder entry alone: the file is never
 * opened, so the token helper locator checks a recorded runtime (about 100 MB
 * for node) at the cost of one lookup. A folder is not a file. Kept apart from
 * FileSystem because only the locator needs it.
 */
export type FileExistence = {
  /** ok(false) when nothing is there or what is there is not a file (a folder, a named pipe); io_failed when the lookup fails (a link loop). */
  readonly exists: (path: string) => Promise<Result<boolean, FileSystemError>>;
};

/** What is at a path: its kind and its size in bytes. `other` is a device, a pipe or a socket. */
export type FileInfo = { readonly kind: 'file' | 'folder' | 'other'; readonly size: number };

/**
 * What is at a path, from its folder entry alone (a stat): the file is never
 * opened, so a write command refuses a folder or a file above its upload limit
 * before it reads a byte. Kept apart from FileSystem because only the local
 * file read of the write commands needs it.
 */
export type FileStat = {
  /** not_found when nothing is there (or a file stands where a folder of the path should be); io_failed when the lookup fails. */
  readonly stat: (path: string) => Promise<Result<FileInfo, FileSystemError>>;
};

/**
 * The names of the entries of a folder. Kept apart from FileSystem because only
 * the run journal needs it: it finds the runs older than 30 days by their names.
 */
export type FolderListing = {
  /** The entry names, in no order; an empty list when the folder is not there. */
  readonly list: (folder: string) => Promise<Result<ReadonlyArray<string>, FileSystemError>>;
};

/** Only `install-browser` needs it: it tells the size of the browsers of other versions. */
export type FolderSize = {
  /** The bytes of all files below the folder. A link counts for nothing, so no file counts two times. */
  readonly sizeOf: (folder: string) => Promise<Result<number, FileSystemError>>;
};

/** Room on the disk, held for the next write of one file. */
export type HeldRoom = {
  /** Writes `content` in the held file, which needs no new room, and renames it over the path. Then the room is given back. */
  readonly save: (content: string) => Promise<Result<void, FileSystemError>>;
  /** Gives the room back. After a save there is nothing left to give back. */
  readonly release: () => Promise<void>;
};

/**
 * Writes that other processes race on: the token cache, replaced whole so a
 * reader never sees half a file, and its lock, created only when absent. Kept
 * apart from FileSystem because only the auth code needs them.
 */
export type AtomicFileWrites = {
  /**
   * Writes `content` to a temp file in the same folder, created with `mode`
   * (a secret is never readable by others, not even briefly) and flushed to
   * disk, then renames it over `path`. The temp file never outlives a failure.
   */
  readonly writeTextAtomic: (path: string, content: string, mode: number) => Promise<Result<void, FileSystemError>>;
  /** Creates `path` with `content` and `mode` only when nothing is there; answers `already_exists` otherwise. */
  readonly createExclusive: (path: string, content: string, mode: number) => Promise<Result<void, FileSystemError | { readonly type: 'already_exists' }>>;
  /**
   * Fills a file beside `path` with `bytes` bytes and flushes it to disk, so a later save
   * of `path` cannot fail on a full disk. Each hold has a file of its own.
   */
  readonly holdRoom: (path: string, bytes: number, mode: number) => Promise<Result<HeldRoom, FileSystemError>>;
  /**
   * Deletes the temp files that a killed process left beside `path`: all of them, or only
   * those older than `olderThanMs`. What cannot be deleted stays, and is no error.
   */
  readonly deleteLeftTemps: (path: string, olderThanMs?: number) => Promise<void>;
};

/** The way to give a file its name only when its content is there. */
export type NewFileLinks = {
  /** A new name in the folder of `path`, for a file that `linkNew` then gives its name. */
  readonly tempBeside: (path: string) => string;
  /** Gives the file `temp` the second name `path` in one step. It never replaces what is there, and fails on a disk with no hard links. */
  readonly linkNew: (temp: string, path: string) => Promise<Result<void, FileSystemError | { readonly type: 'already_exists' }>>;
};

/** The claim of a new file for the output of a command. Not for the lock of the token cache: that is `createExclusive`. */
export type NewFileClaims = {
  /** Makes `path` as an empty file, and its folder. A file, a folder or a link that is there answers `already_exists`. */
  readonly claimNew: (path: string) => Promise<Result<void, FileSystemError | { readonly type: 'already_exists' }>>;
  readonly links: NewFileLinks;
};
