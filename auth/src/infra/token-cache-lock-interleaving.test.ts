import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { TokenCacheLockDeps } from './token-cache-lock.ts';
import { createTokenCacheLock } from './token-cache-lock.ts';

/*
 * Two processes held the lock at once when several started on the lock of a
 * dead one: each read that lock, and the slower one then deleted the new lock
 * of the faster one (review, 2026-12-23). Here one step of one process runs at
 * a time, in an order that a seed gives, so each gap between two file calls is
 * open to every other process. A process can also be killed at any step.
 */

const LOCK = '/virtual/token-cache.json.lock';
const DEAD_PID = 4242;
const STEP_LIMIT = 5_000;
// Later steps kill nobody, so a lock that nobody can take any more is seen.
const KILLS_UNTIL = 40;

type Step = { readonly pid: number; readonly go: () => void };
type Outcome = { readonly heldTogether: number; readonly finished: number; readonly killed: number; readonly left: ReadonlyArray<string> };

// Mulberry32: the same seed gives the same order again.
const randomOf = (seed: number): (() => number) => {
  let state = seed;
  return () => {
    state = (state + 0x6d2b79f5) | 0;
    let mixed = Math.imul(state ^ (state >>> 15), 1 | state);
    mixed = (mixed + Math.imul(mixed ^ (mixed >>> 7), 61 | mixed)) ^ mixed;
    return ((mixed ^ (mixed >>> 14)) >>> 0) / 4_294_967_296;
  };
};

const settle = async (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

const play = async (seed: number, content: string, killRate: number, processes = 3): Promise<Outcome> => {
  const random = randomOf(seed);
  const files = createFileSystemFake();
  files.seed(LOCK, content);
  const paths = new Set([LOCK]);
  const pending: Array<Step> = [];
  const dead = new Set([DEAD_PID]);
  const inside = new Set<number>();
  let clock = 0;
  let heldTogether = 0;
  let finished = 0;
  const turn = async (pid: number): Promise<void> => new Promise((resolve) => pending.push({ pid, go: resolve }));

  const start = async (pid: number): Promise<void> => {
    const fs: TokenCacheLockDeps['fs'] = {
      ...files,
      createExclusive: async (path, text, mode) => {
        await turn(pid);
        paths.add(path);
        return files.createExclusive(path, text, mode);
      },
      readJson: async <T>(path: string) => {
        await turn(pid);
        return files.readJson<T>(path);
      },
      deleteIfExists: async (path) => {
        await turn(pid);
        return files.deleteIfExists(path);
      },
    };
    const wait = async (ms: number): Promise<void> => {
      await turn(pid);
      clock += ms;
    };
    let owners = 0;
    const newOwnerId = (): string => {
      owners += 1;
      return `owner-${pid}-${owners}`;
    };
    const lock = createTokenCacheLock({ fs, lockPath: LOCK, pid, host: 'here', now: () => clock, isProcessAlive: (other) => !dead.has(other), wait, newOwnerId });
    const result = await lock.withLock('browser', 100_000, async () => {
      inside.add(pid);
      if (inside.size > 1) heldTogether += 1;
      await turn(pid);
      await turn(pid);
      inside.delete(pid);
    });
    if (result.ok) finished += 1;
  };

  for (let pid = 1; pid <= processes; pid += 1) void start(pid);
  await settle();
  for (let steps = 0; pending.length > 0 && steps < STEP_LIMIT; steps += 1) {
    const [step] = pending.splice(Math.floor(random() * pending.length), 1);
    if (step === undefined) break;
    if (steps < KILLS_UNTIL && random() < killRate) {
      dead.add(step.pid);
      inside.delete(step.pid);
    } else step.go();
    await settle();
  }
  return { heldTogether, finished, killed: dead.size - 1, left: [...paths].filter((path) => files.has(path)) };
};

const lockOf = (fields: Record<string, unknown>): string => JSON.stringify({ owner: 'other', pid: DEAD_PID, host: 'here', startedAt: 0, purpose: 'browser', ...fields });

const playAll = async (rounds: number, content: string, killRate: number): Promise<ReadonlyArray<Outcome>> => {
  const outcomes: Array<Outcome> = [];
  for (let seed = 1; seed <= rounds; seed += 1) outcomes.push(await play(seed, content, killRate));
  return outcomes;
};

describe('three processes that start on a lock that nobody holds any more', () => {
  it.each([
    ['of a dead process', lockOf({})],
    ['that a crash left unreadable', ''],
    ['whose owner name is a path', lockOf({ owner: '../../a/b' })],
  ])('never hold the lock %s together, and each one gets it, in 700 orders of their steps', async (_label, content) => {
    const outcomes = await playAll(700, content, 0);
    expect(outcomes.filter((outcome) => outcome.heldTogether > 0).length).toBe(0);
    expect(outcomes.filter((outcome) => outcome.finished !== 3).length).toBe(0);
    expect(outcomes.flatMap((outcome) => outcome.left)).toEqual([]);
  });

  it('never hold it together when some are killed at any step, and the others still get it', async () => {
    const outcomes = await playAll(1_500, lockOf({}), 0.05);
    expect(outcomes.filter((outcome) => outcome.killed > 0).length).toBeGreaterThan(500);
    expect(outcomes.filter((outcome) => outcome.heldTogether > 0).length).toBe(0);
    expect(outcomes.filter((outcome) => outcome.finished + outcome.killed < 3).length).toBe(0);
  });
});
