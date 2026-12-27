import { afterEach, describe, expect, it } from 'bun:test';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { err, ok } from '../domain/result.ts';
import { parseRunId } from '../domain/run-id.ts';
import type { RunId } from '../domain/run-id.ts';
import { createNodeFileSystem } from './filesystem-node.ts';
import type { LockDisk, LockSelf } from './run-lock-files.ts';
import { createRunLock, processRuns } from './run-lock-files.ts';

/* The lock of the undo of one run, on a real disk in a temp folder. */

const dirs: string[] = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'run-lock-'));
  dirs.push(dir);
  return dir;
};

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

const parsed = parseRunId('20261118T090507Z-0a1b2c3d');
if (!parsed.ok) throw new Error('the run id');
const RUN: RunId = parsed.value;

const DEAD = 41;
const SELF: LockSelf = { pid: 7, host: 'this-host', session: 'mine', isAlive: (pid) => pid !== DEAD };

const seed = (folder: string, number: number, holder: unknown): void => {
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, `${RUN}.${number}.lock`), typeof holder === 'string' ? holder : JSON.stringify(holder));
};

const lockOf = (folder: string, self: LockSelf = SELF, disk: LockDisk = createNodeFileSystem()): ReturnType<typeof createRunLock> => createRunLock(folder, disk, self);

const LEFT = { pid: DEAD, host: 'this-host', session: 'other' };

describe('the lock of a run', () => {
  it('is a file with the process that holds it while the task runs, and is gone after it', async () => {
    const folder = join(scratch(), 'runs');
    const answer = await lockOf(folder)(RUN, async () => {
      expect(JSON.parse(readFileSync(join(folder, `${RUN}.1.lock`), 'utf-8'))).toEqual({ pid: 7, host: 'this-host', session: 'mine' });
      return 'done';
    });
    expect(answer).toEqual(ok('done'));
    expect(readdirSync(folder)).toEqual([]);
  });

  it('is given back when the task throws', async () => {
    const folder = scratch();
    await expect(
      lockOf(folder)(RUN, async () => {
        throw new Error('stopped');
      })
    ).rejects.toThrow('stopped');
    expect(readdirSync(folder)).toEqual([]);
  });

  it('is busy for a second task of the same process, and for another process that runs', async () => {
    const folder = scratch();
    const file = join(folder, `${RUN}.1.lock`);
    await lockOf(folder)(RUN, async () => {
      for (const self of [SELF, { ...SELF, pid: 8, session: 'other' }]) expect(await lockOf(folder, self)(RUN, async () => 'two')).toEqual(err({ type: 'busy', file }));
    });
  });

  it('does not hold back the undo of another run', async () => {
    const folder = scratch();
    seed(folder, 1, { ...LEFT, pid: 8 });
    const other = parseRunId('20261118T090507Z-ffffffff');
    expect(await lockOf(folder)(other.ok ? other.value : RUN, async () => 'done')).toEqual(ok('done'));
  });

  it('that a killed process left holds nobody back: the next one takes the next number, and leaves the old file', async () => {
    const folder = scratch();
    seed(folder, 9, LEFT);
    seed(folder, 10, LEFT);
    expect(await lockOf(folder)(RUN, async () => readdirSync(folder).length)).toEqual(ok(3));
    expect(readdirSync(folder).toSorted((a, b) => a.localeCompare(b))).toEqual([`${RUN}.10.lock`, `${RUN}.9.lock`]);
  });

  it('that a process with the same pid left before a restart holds nobody back', async () => {
    const folder = scratch();
    seed(folder, 1, { pid: 7, host: 'this-host', session: 'before the restart' });
    expect(await lockOf(folder)(RUN, async () => 'done')).toEqual(ok('done'));
  });

  it('is busy when it cannot be known who holds it: another computer, or a file that is not readable', async () => {
    for (const holder of [{ ...LEFT, host: 'other-host' }, '', 'null', { ...LEFT, pid: 'x' }, { ...LEFT, host: 1 }, { ...LEFT, session: 1 }]) {
      const folder = scratch();
      seed(folder, 1, holder);
      expect(await lockOf(folder)(RUN, async () => 'done')).toEqual(err({ type: 'busy', file: join(folder, `${RUN}.1.lock`) }));
    }
  });

  it('is busy when another process takes the same number first', async () => {
    const disk: LockDisk = { ...createNodeFileSystem(), createExclusive: async () => err({ type: 'already_exists' }) };
    expect(await lockOf('runs', SELF, disk)(RUN, async () => 'done')).toEqual(err({ type: 'busy', file: join('runs', `${RUN}.1.lock`) }));
  });

  it('runs no task when the disk fails', async () => {
    const files = createNodeFileSystem();
    const failures: ReadonlyArray<readonly [Partial<LockDisk>, string]> = [
      [{ list: async () => err({ type: 'io_failed', message: 'no list' }) }, 'no list'],
      [{ list: async () => err({ type: 'not_found' }) }, 'not found'],
      [{ createExclusive: async () => err({ type: 'io_failed', message: 'the disk is full' }) }, 'the disk is full'],
    ];
    for (const [broken, message] of failures) {
      const answer = await lockOf('runs', SELF, { ...files, ...broken })(RUN, async () => expect.unreachable('the task'));
      expect(answer).toEqual(err({ type: 'io_failed', message }));
    }
  });
});

describe('the process of a lock', () => {
  it('runs when this process may signal it or not, and does not run when there is none', () => {
    expect(processRuns(process.pid)).toBe(true);
    const kill = process.kill;
    const answering = (code: string): boolean => {
      process.kill = () => {
        throw Object.assign(new Error(code), { code });
      };
      try {
        return processRuns(1);
      } finally {
        process.kill = kill;
      }
    };
    expect([answering('EPERM'), answering('ESRCH')]).toEqual([true, false]);
  });
});
