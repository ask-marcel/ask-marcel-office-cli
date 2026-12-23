import { ok } from '../../domain/result.ts';
import type { Result } from '../../domain/result.ts';
import type { AtomicFileWrites, FileSystem, FileSystemError, NewFileClaims } from '../ports/filesystem.ts';

/** Where `--output-path` writes: the file system itself, or `newFilesOnly` over it. */
export type OutputWrites = {
  readonly writeText: (path: string, content: string) => Promise<Result<void, NewFileError>>;
  readonly writeBytes: (path: string, bytes: Uint8Array) => Promise<Result<void, NewFileError>>;
};
/**
 * The writes of one call. `discard` takes back each file that the call made, and
 * answers the paths that it could not remove. `temporaryLeft` gives the temporary
 * files that a good write could not remove.
 */
export type NewFileWrites = OutputWrites & { readonly discard: () => Promise<ReadonlyArray<string>>; readonly temporaryLeft: () => ReadonlyArray<string> };
export type NewFileError = FileSystemError | { readonly type: 'already_exists' };

/** The file system that `newFilesOnly` writes with. */
export type NewFileTarget = Pick<FileSystem, 'writeText' | 'writeBytes' | 'deleteIfExists'> & Pick<AtomicFileWrites, 'createExclusive'> & Partial<NewFileClaims>;

// The mode of a plain write: the umask of the user takes its bits away.
const PLAIN_FILE = 0o666;

/**
 * Writes that never replace a file. The content goes to a file with a temporary
 * name, and a hard link then gives it its own name, only when nothing is there:
 * the check and the claim are one step, and a program that is killed before it
 * leaves nothing under that name. A file, a folder or a link that is there is
 * refused, and of two calls at the same time one gets the path.
 *
 * On a disk with no hard links the path is first made as an empty file, with an
 * exclusive open, and the content then goes into it. A kill between these two
 * steps leaves the empty file.
 *
 * If a write fails, or a later step of the call (`discard`), the file goes away,
 * so the same call can run again.
 */
export const newFilesOnly = (files: NewFileTarget): NewFileWrites => {
  const made = new Set<string>();
  const temporary = new Set<string>();
  const { links } = files;
  // The two adapters have the claim. Without it (a fake), an exclusive create does the same.
  const claimNew = files.claimNew ?? (async (path) => files.createExclusive(path, '', PLAIN_FILE));

  const remove = async (path: string): Promise<void> => {
    if ((await files.deleteIfExists(path)).ok) made.delete(path);
  };

  // Whether the path has the new file. If not, the claim runs: it refuses a path
  // that is there, and its error names the path that the caller gave.
  const placeByLink = async (path: string, write: (target: string) => Promise<Result<void, FileSystemError>>): Promise<boolean> => {
    if (links === undefined) return false;
    const temp = links.tempBeside(path);
    made.add(temp);
    temporary.add(temp);
    const written = await write(temp);
    const linked = written.ok ? await links.linkNew(temp, path) : written;
    if (linked.ok) made.add(path);
    await remove(temp);
    return linked.ok;
  };

  const place = async (path: string, write: (target: string) => Promise<Result<void, FileSystemError>>): Promise<Result<void, NewFileError>> => {
    if (await placeByLink(path, write)) return ok(undefined);
    const claim = await claimNew(path);
    if (!claim.ok) return claim;
    made.add(path);
    return write(path);
  };

  return {
    temporaryLeft: () => [...made].filter((path) => temporary.has(path)),
    writeText: async (path, content) => place(path, async (target) => files.writeText(target, content)),
    writeBytes: async (path, bytes) => place(path, async (target) => files.writeBytes(target, bytes)),
    discard: async () => {
      await Promise.all([...made].map(remove));
      return [...made];
    },
  };
};
