import type { Result } from '../../domain/result.ts';
import type { AtomicFileWrites, FileSystem, FileSystemError, NewFileClaims } from '../ports/filesystem.ts';

/** Where `--output-path` writes: the file system itself, or `newFilesOnly` over it. */
export type OutputWrites = {
  readonly writeText: (path: string, content: string) => Promise<Result<void, NewFileError>>;
  readonly writeBytes: (path: string, bytes: Uint8Array) => Promise<Result<void, NewFileError>>;
};
/** The writes of one call. `discard` takes back each file that the call made. */
export type NewFileWrites = OutputWrites & { readonly discard: () => Promise<void> };
export type NewFileError = FileSystemError | { readonly type: 'already_exists' };

type Files = Pick<FileSystem, 'writeText' | 'writeBytes' | 'deleteIfExists'> & Pick<AtomicFileWrites, 'createExclusive'> & Partial<NewFileClaims>;

// The mode of a plain write: the umask of the user takes its bits away.
const PLAIN_FILE = 0o666;

/**
 * Writes that never replace a file. The path is first made as an empty file with
 * an exclusive open, which is the check and the claim in one step: a file, a
 * folder or a link that is there is refused, and of two calls at the same time
 * one gets the path. The content then goes into the file that this call made.
 * If that write fails, or a later step of the call (`discard`), the file goes
 * away, so the same call can run again.
 */
export const newFilesOnly = (files: Files): NewFileWrites => {
  const made = new Set<string>();
  // The two adapters have the claim. Without it (a fake), an exclusive create does the same.
  const claimNew = files.claimNew ?? (async (path) => files.createExclusive(path, '', PLAIN_FILE));
  const claimed = async (path: string, write: () => Promise<Result<void, FileSystemError>>): Promise<Result<void, NewFileError>> => {
    const claim = await claimNew(path);
    if (!claim.ok) return claim;
    made.add(path);
    return write();
  };
  return {
    writeText: async (path, content) => claimed(path, async () => files.writeText(path, content)),
    writeBytes: async (path, bytes) => claimed(path, async () => files.writeBytes(path, bytes)),
    discard: async () => {
      await Promise.all([...made].map((path) => files.deleteIfExists(path)));
    },
  };
};
