/*
 * The removal of a lock file, by one process only.
 *
 * To read the lock and then delete it are two steps. Between them, another
 * process could delete the same lock and take a new one, and that new lock was
 * the one deleted: two processes held the lock (25 of 200 starts, 2026-12-23).
 * No system that we run on can delete a file only when its content is the same.
 *
 * So a process first claims the removal of the lock of one owner: a second file,
 * created only when absent, with the owner in its name. Only the claimant
 * deletes that lock, and it reads the lock again after the claim. An owner is
 * new for each hold, so from the claim to the delete the lock at the path stays
 * the lock of that owner, or it is gone and the claimant deletes nothing. The
 * holder releases its lock in the same way. Only when a full disk has no room for
 * its claim, and it is in the first half of its time, it deletes its lock with no
 * claim: until the end of that time, no other process claims the lock of a holder
 * that lives.
 *
 * A claimant that ended before its delete leaves its claim. Nobody deletes the
 * claim of another process (that would be the same gap again): the next one
 * makes the claim of the next step, which again only one process can make.
 */
import type { AtomicFileWrites, FileSystem } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';

export type LockRemovalDeps = {
  readonly fs: FileSystem & AtomicFileWrites;
  readonly lockPath: string;
  readonly pid: number;
  readonly host: string;
  readonly now: () => number;
  readonly isProcessAlive: (pid: number) => boolean;
  readonly wait: (ms: number) => Promise<void>;
};

type Claim = { readonly pid: number; readonly host: string; readonly startedAt: number };

/**
 * A removal takes a few milliseconds. The end of a claimant on this host is
 * known from its process; this limit is for a claimant that seems alive: a new
 * process has its number, the host has a new name, or its deletes fail.
 */
export const CLAIM_LIMIT_MS = 10 * 60_000;
const REREAD_MS = 100;

const isClaim = (value: unknown): value is Claim => {
  if (typeof value !== 'object' || value === null) return false;
  const { pid, host, startedAt } = value as Record<string, unknown>;
  return typeof pid === 'number' && typeof host === 'string' && typeof startedAt === 'number';
};

// The owner comes from the content of a file: only letters, digits and `-` go into a path.
const claimPath = (lockPath: string, owner: string, step: number): string => `${lockPath}.${owner.replaceAll(/[^A-Za-z0-9-]/g, '_').slice(0, 64)}.${step}`;

// `isSurelyOurs` is only for the holder itself: nobody else can claim its lock now.
type LockRemoval = (owner: string, isStillThere: () => Promise<boolean>, isSurelyOurs?: () => boolean) => Promise<string | undefined>;

export const createLockRemoval = (deps: LockRemovalDeps): LockRemoval => {
  const readClaim = async (path: string): Promise<Claim | 'gone' | 'unreadable'> => {
    const read = await deps.fs.readJson<unknown>(path);
    if (!read.ok) return read.error.type === 'not_found' ? 'gone' : 'unreadable';
    return isClaim(read.value) ? read.value : 'unreadable';
  };

  // `abandoned`: the process of this claim ended before it finished. A claim that is
  // gone was finished. One that is unreadable can be in the middle of its write.
  const stateOf = async (path: string): Promise<'gone' | 'held' | 'abandoned'> => {
    const first = await readClaim(path);
    if (first === 'unreadable') await deps.wait(REREAD_MS);
    const claim = first === 'unreadable' ? await readClaim(path) : first;
    if (claim === 'gone') return 'gone';
    if (claim === 'unreadable') return 'abandoned';
    const ended = (claim.host === deps.host && !deps.isProcessAlive(claim.pid)) || Math.abs(deps.now() - claim.startedAt) > CLAIM_LIMIT_MS;
    return ended ? 'abandoned' : 'held';
  };

  const claimRemoval = async (owner: string): Promise<{ readonly mine?: string; readonly blockedBy?: string; readonly nobodyClaimed?: boolean }> => {
    for (let step = 0; ; step += 1) {
      const path = claimPath(deps.lockPath, owner, step);
      const claim: Claim = { pid: deps.pid, host: deps.host, startedAt: deps.now() };
      const made = await deps.fs.createExclusive(path, JSON.stringify(claim), 0o600);
      if (made.ok) return { mine: path };
      if (made.error.type !== 'already_exists') return { nobodyClaimed: step === 0 };
      const left = await stateOf(path);
      if (left !== 'abandoned') return left === 'held' ? { blockedBy: path } : {};
    }
  };

  // Deletes the lock of `owner`, unless another process has its removal: then it
  // answers the path of the claim of that process.
  return async (owner, isStillThere, isSurelyOurs = (): boolean => false) => {
    const { mine, blockedBy, nobodyClaimed = false } = await claimRemoval(owner);
    if (mine === undefined) {
      // The time is looked at last, right before the delete: the computer can sleep during the read.
      if (nobodyClaimed && (await isStillThere()) && isSurelyOurs()) await deps.fs.deleteIfExists(deps.lockPath);
      return blockedBy;
    }
    if (await isStillThere()) await deps.fs.deleteIfExists(deps.lockPath);
    await deps.fs.deleteIfExists(mine);
    return undefined;
  };
};
