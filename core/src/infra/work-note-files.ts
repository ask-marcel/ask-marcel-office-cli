import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { err, ok } from '../domain/result.ts';
import type { AtomicFileWrites, FileSystemError } from '../use-cases/ports/filesystem.ts';
import type { JournalIoError, RunJournal } from '../use-cases/ports/run-journal.ts';
import type { LockDisk } from './run-lock-files.ts';
import { createRunLock } from './run-lock-files.ts';

/*
 * The notes of the changes that are at work, beside the records of the runs. A
 * command that is killed has no record yet: its note says to the next run of
 * the same change what is made already. The name of the file is a hash of the
 * change, because an id of Graph can differ from another one only by the case
 * of a letter.
 */

export type NoteDisk = LockDisk & Pick<AtomicFileWrites, 'writeTextAtomic'>;

// A note, or a lock that a killed command left.
const NOTE_FILE = /^work-[0-9a-f]{32}(?:\.json|\.\d+\.lock)$/;

const nameOf = (key: string): string => `work-${createHash('sha256').update(key).digest('hex').slice(0, 32)}`;

const ioFailed = (error: Exclude<FileSystemError, { type: 'not_found' }>): JournalIoError => ({ type: 'io_failed', message: error.message });

export const createWorkNotes = (folder: string, disk: NoteDisk): NonNullable<RunJournal['work']> => {
  // A left lock has no record that says its time, so it holds the time itself.
  const lock = createRunLock(folder, disk, undefined, () => ({ at: new Date().toISOString() }));
  return async (key, task) => {
    const file = join(folder, `${nameOf(key)}.json`);
    const done = await lock(nameOf(key), async () => {
      const read = await disk.readJson<unknown>(file);
      if (!read.ok && read.error.type === 'io_failed') return err(ioFailed(read.error));
      // A file that is not JSON is a note that nobody can read: `null` is refused by the reader.
      const kept = read.ok || read.error.type === 'parse_failed' ? { kept: read.ok ? read.value : null } : {};
      const keep = async (data: unknown): ReturnType<Parameters<typeof task>[0]['keep']> => {
        const written = await disk.writeTextAtomic(file, `${JSON.stringify(data)}\n`, 0o600);
        return written.ok || written.error.type === 'not_found' ? ok(undefined) : err(ioFailed(written.error));
      };
      return ok(await task({ file, ...kept, keep, end: async () => disk.deleteIfExists(file) }));
    });
    return done.ok ? done.value : done;
  };
};

const timeOf = (note: unknown): number => {
  const { at } = (note ?? {}) as { readonly at?: unknown };
  return typeof at === 'string' ? Date.parse(at) : Number.NaN;
};

/** Removes the notes and the locks from before `cutoff`: their run was killed, and nobody ran it again. */
export const removeOldNotes = async (disk: NoteDisk, folder: string, names: ReadonlyArray<string>, cutoff: Date): Promise<void> => {
  for (const name of names.filter((one) => NOTE_FILE.test(one))) {
    const read = await disk.readJson<unknown>(join(folder, name));
    if (read.ok && timeOf(read.value) < cutoff.getTime()) await disk.deleteIfExists(join(folder, name));
  }
};
