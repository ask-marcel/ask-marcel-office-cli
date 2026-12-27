import { hostname } from 'node:os';
import { join } from 'node:path';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { AtomicFileWrites, FileSystem, FileSystemError, FolderListing } from '../use-cases/ports/filesystem.ts';
import type { RunLockError } from '../use-cases/ports/run-journal.ts';

/*
 * The lock of the undo of one run: two undos of a run at the same time would
 * each make the copy that the undo makes. The lock is a file beside the record,
 * `<runId>.<n>.lock`, that says which process holds it.
 *
 * A killed process leaves its file. The next undo does not delete that file: a
 * delete could hit the lock that a third undo took in between. It takes the
 * next number instead, which only one process can create. So the file with the
 * highest number is the lock, and one of a process that is gone holds nobody
 * back, however old or new it is. The files of dead processes go with the
 * record after 30 days.
 */

export type LockDisk = Pick<FileSystem, 'readJson' | 'deleteIfExists'> & Pick<AtomicFileWrites, 'createExclusive'> & FolderListing;

/**
 * Who takes the lock, and how to see if the process of another lock still runs.
 * `session` is new in each process: after a restart of the computer another
 * process can have the same `pid`.
 */
export type LockSelf = { readonly pid: number; readonly host: string; readonly session: string; readonly isAlive: (pid: number) => boolean };

type Holder = Omit<LockSelf, 'isAlive'>;

const LOCK_FILE = /^(.+)\.(\d+)\.lock$/;

/** A process that this one may not signal (EPERM) still runs. */
export const processRuns = (pid: number): boolean => {
  try {
    process.kill(pid, 0);
    return true;
  } catch (e) {
    return (e as NodeJS.ErrnoException).code === 'EPERM';
  }
};

const THIS_PROCESS: LockSelf = { pid: process.pid, host: hostname(), session: crypto.randomUUID(), isAlive: processRuns };

const isHolder = (value: unknown): value is Holder => {
  const holder = value as Partial<Holder> | null;
  return typeof holder?.pid === 'number' && typeof holder.host === 'string' && typeof holder.session === 'string';
};

const messageOf = (error: FileSystemError): string => (error.type === 'not_found' ? 'not found' : error.message);

const lastNumber = (names: ReadonlyArray<string>, runId: string): number => {
  const numbers = names.flatMap((name) => {
    const [, run, number] = LOCK_FILE.exec(name) ?? [];
    return run === runId ? [Number(number)] : [];
  });
  return Math.max(0, ...numbers);
};

/** `runId`: the id of a run, or another name for a file. Runs a task while this process holds the lock of the run; `busy` when another one holds it, or can hold it. `more` goes in the file too: it never says who holds the lock. */
export const createRunLock = (folder: string, disk: LockDisk, self: LockSelf = THIS_PROCESS, more: () => Readonly<Record<string, string>> = () => ({})) => {
  const holder: Holder = { pid: self.pid, host: self.host, session: self.session };
  const runs = (other: Holder): boolean => (other.pid === self.pid ? other.session === self.session : self.isAlive(other.pid));

  // A file that cannot be read, or of another computer, can be the lock of a process that runs.
  const isLeft = async (path: string): Promise<boolean> => {
    const read = await disk.readJson<unknown>(path);
    return read.ok && isHolder(read.value) && read.value.host === self.host && !runs(read.value);
  };

  const take = async (runId: string): Promise<Result<string, RunLockError>> => {
    const listed = await disk.list(folder);
    if (!listed.ok) return err({ type: 'io_failed', message: messageOf(listed.error) });
    const pathOf = (number: number): string => join(folder, `${runId}.${number}.lock`);
    const last = lastNumber(listed.value, runId);
    if (last > 0 && !(await isLeft(pathOf(last)))) return err({ type: 'busy', file: pathOf(last) });
    const path = pathOf(last + 1);
    const created = await disk.createExclusive(path, JSON.stringify({ ...holder, ...more() }), 0o600);
    if (created.ok) return ok(path);
    return err(created.error.type === 'already_exists' ? { type: 'busy', file: path } : { type: 'io_failed', message: messageOf(created.error) });
  };

  return async <T>(runId: string, task: () => Promise<T>): Promise<Result<T, RunLockError>> => {
    const path = await take(runId);
    if (!path.ok) return path;
    try {
      return ok(await task());
    } finally {
      await disk.deleteIfExists(path.value);
    }
  };
};
