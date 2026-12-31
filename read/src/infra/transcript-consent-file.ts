import { join } from 'node:path';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { AtomicFileWrites, FileSystem, FileSystemError } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { ConsentError, TranscriptConsent } from '../use-cases/ports/transcript-consent.ts';

/*
 * The word of the user on disk: `transcript-access.json` in the `.ask-marcel`
 * folder of the home folder, as `{ "version": 1, "companyAllowsApps": true,
 * "accountId": "<id>" }`. A file of another form counts as no word (fail closed).
 */

export type ConsentDisk = Pick<FileSystem, 'readJson' | 'deleteIfExists'> & Pick<AtomicFileWrites, 'writeTextAtomic'>;

const wordOf = (error: FileSystemError): string => (error.type === 'not_found' ? 'not found' : error.message);

const accountOf = (parsed: unknown): string | undefined => {
  if (typeof parsed !== 'object' || parsed === null) return undefined;
  const { version, companyAllowsApps, accountId } = parsed as Readonly<Record<string, unknown>>;
  return version === 1 && companyAllowsApps === true && typeof accountId === 'string' && accountId !== '' ? accountId : undefined;
};

/** `home` and `disk` are asked at each call, so the registry can be built before either is known. */
export const createTranscriptConsent = (home: () => string, disk: () => ConsentDisk): TranscriptConsent => {
  const path = (): string => join(home(), '.ask-marcel', 'transcript-access.json');
  const written = (result: Result<void, FileSystemError>): Result<void, ConsentError> =>
    result.ok ? result : err({ type: 'io_failed', message: `${path()} cannot be changed: ${wordOf(result.error)}` });
  return {
    path,
    accountId: async () => {
      const read = await disk().readJson<unknown>(path());
      if (!read.ok) return read.error.type === 'not_found' ? ok(undefined) : err({ type: 'unreadable', message: `${path()} cannot be read: ${read.error.message}` });
      const account = accountOf(read.value);
      return account === undefined ? err({ type: 'unreadable', message: `${path()} does not have the form that this version writes.` }) : ok(account);
    },
    give: async (accountId) => written(await disk().writeTextAtomic(path(), `${JSON.stringify({ version: 1, companyAllowsApps: true, accountId }, null, 2)}\n`, 0o600)),
    takeBack: async () => written(await disk().deleteIfExists(path())),
  };
};
