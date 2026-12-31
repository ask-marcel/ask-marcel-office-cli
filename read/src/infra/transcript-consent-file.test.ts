import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { TranscriptConsent } from '../use-cases/ports/transcript-consent.ts';
import type { ConsentDisk } from './transcript-consent-file.ts';
import { createTranscriptConsent } from './transcript-consent-file.ts';

// The word of the user on disk. A file that is not exactly what this version writes is no word.

const FILE = join('/home/alex', '.ask-marcel', 'transcript-access.json');
const GOOD = { version: 1, companyAllowsApps: true, accountId: 'account-1' };

const setUp = (): { readonly fs: ReturnType<typeof createFileSystemFake>; readonly consent: TranscriptConsent } => {
  const fs = createFileSystemFake();
  return {
    fs,
    consent: createTranscriptConsent(
      () => '/home/alex',
      () => fs
    ),
  };
};

describe('the word of the user on disk', () => {
  it('is not there before it is given, and is of one account after, in a file for the user only', async () => {
    const { fs, consent } = setUp();
    expect(consent.path()).toBe(FILE);
    expect(await consent.accountId()).toEqual(ok(undefined));
    expect(await consent.give('account-1')).toMatchObject({ ok: true });
    expect(await consent.accountId()).toEqual(ok('account-1'));
    expect(JSON.parse(fs.snapshot(FILE) ?? '')).toEqual(GOOD);
    expect(fs.snapshotMode(FILE)).toBe(0o600);
  });

  it('is gone after it is taken back, also when it was never given', async () => {
    const { fs, consent } = setUp();
    await consent.give('account-1');
    expect(await consent.takeBack()).toMatchObject({ ok: true });
    expect(fs.has(FILE)).toBe(false);
    expect(await consent.takeBack()).toMatchObject({ ok: true });
  });

  it('is unreadable, not a yes, for a file of any other form', async () => {
    const wrong = [
      null,
      'yes',
      [],
      {},
      { ...GOOD, version: 2 },
      { ...GOOD, companyAllowsApps: 'true' },
      { ...GOOD, companyAllowsApps: false },
      { ...GOOD, accountId: '' },
      { ...GOOD, accountId: 7 },
    ];
    for (const content of ['{ half', ...wrong.map((value) => JSON.stringify(value))]) {
      const { fs, consent } = setUp();
      fs.seed(FILE, content);
      expect(await consent.accountId()).toMatchObject({ ok: false, error: { type: 'unreadable', message: expect.stringContaining(FILE) } });
    }
  });

  it('names the file and the reason when the disk refuses', async () => {
    const io = err({ type: 'io_failed', message: 'EACCES' } as const);
    const missing = err({ type: 'not_found' } as const);
    const disk: ConsentDisk = { readJson: async () => io, writeTextAtomic: async () => io, deleteIfExists: async () => missing };
    const consent = createTranscriptConsent(
      () => '/home/alex',
      () => disk
    );
    expect(await consent.accountId()).toEqual(err({ type: 'unreadable', message: `${FILE} cannot be read: EACCES` }));
    expect(await consent.give('a')).toEqual(err({ type: 'io_failed', message: `${FILE} cannot be changed: EACCES` }));
    expect(await consent.takeBack()).toEqual(err({ type: 'io_failed', message: `${FILE} cannot be changed: not found` }));
  });
});
