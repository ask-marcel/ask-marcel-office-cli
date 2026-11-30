import { join } from 'node:path';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { AtomicFileWrites, FileSystem, FileSystemError } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { SwitchStore, SwitchStoreError } from '../use-cases/ports/switch-store.ts';

/*
 * The command switches on disk (ADR 0006): `write-commands.json` in the
 * `.ask-marcel` folder of the home folder, as `{ "version": 1, "enabled": [names] }`.
 * The file is written whole (a temp file, then a rename) with mode 0600, as the
 * other files of that folder. An absent file holds no name. Nothing here logs.
 */

/** The file of the command switches under a home folder. */
export const switchFilePath = (home: string): string => join(home, '.ask-marcel', 'write-commands.json');

/** What the store needs of the disk. */
export type SwitchDisk = Pick<FileSystem, 'readJson'> & Pick<AtomicFileWrites, 'writeTextAtomic'>;

const isNames = (value: unknown): value is ReadonlyArray<string> => Array.isArray(value) && value.every((name) => typeof name === 'string');

// The names of a parsed file, when it holds the version 1 format.
const namesOf = (parsed: unknown): ReadonlyArray<string> | undefined => {
  if (typeof parsed !== 'object' || parsed === null) return undefined;
  const { version, enabled } = parsed as { readonly version?: unknown; readonly enabled?: unknown };
  return version === 1 && isNames(enabled) ? enabled : undefined;
};

// Why a read failed, or undefined when the file is absent.
const readProblem = (path: string, error: FileSystemError): string | undefined => {
  if (error.type === 'not_found') return undefined;
  return error.type === 'parse_failed' ? `${path} is not JSON: ${error.message}` : `${path} cannot be read: ${error.message}`;
};

const load = async (path: string, disk: SwitchDisk): Promise<Result<ReadonlyArray<string>, SwitchStoreError>> => {
  const read = await disk.readJson<unknown>(path);
  if (!read.ok) {
    const problem = readProblem(path, read.error);
    return problem === undefined ? ok([]) : err({ type: 'unreadable', message: problem });
  }
  const names = namesOf(read.value);
  if (names !== undefined) return ok(names);
  return err({ type: 'unreadable', message: `${path} does not hold the version 1 format (a \`version\` of 1 and an \`enabled\` list of names).` });
};

export const createSwitchStore = (path: string, disk: SwitchDisk): SwitchStore => ({
  path,
  load: async () => load(path, disk),
  save: async (enabled) => {
    const written = await disk.writeTextAtomic(path, `${JSON.stringify({ version: 1, enabled }, null, 2)}\n`, 0o600);
    if (written.ok) return written;
    return err({ type: 'io_failed', message: `${path} cannot be written: ${written.error.type === 'not_found' ? 'not found' : written.error.message}` });
  },
});
