/*
 * One process of run-lock-processes.test.ts. In each round, all the workers
 * want the lock of the same run at the same moment, over a lock that a killed
 * process left. The holder makes a marker file that must not be there: a marker
 * that is there means two holders. With `hold`, it takes the lock and waits to
 * be killed. It prints the rounds with two holders and those it did not end.
 */
import { closeSync, existsSync, mkdirSync, openSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createNodeFileSystem } from '../infra/filesystem-node.ts';
import { createRunLock } from '../infra/run-lock-files.ts';
import { newRunId } from '../domain/run-id.ts';

const [dir = '', worker = '', rounds = '0', workers = '0', hold = ''] = process.argv.slice(2);
const pause = async (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

const lock = createRunLock(join(dir, 'runs'), createNodeFileSystem());
const runOf = (round: number): ReturnType<typeof newRunId> => newRunId(new Date('2026-11-18T09:05:07Z'), round.toString(16).padStart(8, '0'));

const together: Array<number> = [];
const failed: Array<number> = [];

const meet = async (round: number): Promise<void> => {
  mkdirSync(join(dir, `${round}`), { recursive: true });
  closeSync(openSync(join(dir, `${round}`, `ready-${worker}`), 'w'));
  const others = Array.from({ length: Number(workers) }, (_, i) => join(dir, `${round}`, `ready-${i}`));
  while (!others.every((path) => existsSync(path))) await pause(0);
};

const holdAlone = async (round: number): Promise<void> => {
  const marker = join(dir, `${round}`, 'holder');
  try {
    closeSync(openSync(marker, 'wx'));
  } catch {
    together.push(round);
    return;
  }
  await pause(1);
  rmSync(marker, { force: true });
};

// Another holder answers `busy`, so each worker asks until it had the lock.
const work = async (round: number): Promise<void> => {
  await meet(round);
  for (let asks = 0; asks < 5000; asks += 1) {
    const answer = await lock(runOf(round), async () => holdAlone(round));
    if (answer.ok) return;
    await pause(1);
  }
  failed.push(round);
};

if (hold === 'hold') {
  await lock(runOf(0), async () => {
    writeFileSync(join(dir, 'held'), '');
    await pause(60_000);
  });
}
for (let round = 0; round < Number(rounds); round += 1) await work(round);
process.stdout.write(JSON.stringify({ together, failed }));
