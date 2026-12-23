/*
 * One process of token-cache-lock-processes.test.ts. In each round, all the
 * workers take the same lock at the same moment. The holder makes a marker file
 * that must not be there: a marker that is there means two holders.
 * It prints the rounds with two holders and the rounds that failed.
 */
import { closeSync, existsSync, openSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { createSystemTokenCacheLock } from '../infra/token-cache-lock.ts';

const [dir = '', worker = '', rounds = '0', workers = '0'] = process.argv.slice(2);
const pause = async (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

const together: Array<number> = [];
const failed: Array<string> = [];

const meet = async (round: number): Promise<void> => {
  closeSync(openSync(join(dir, `${round}`, `ready-${worker}`), 'w'));
  const others = Array.from({ length: Number(workers) }, (_, i) => join(dir, `${round}`, `ready-${i}`));
  while (!others.every((path) => existsSync(path))) await pause(0);
};

for (let round = 0; round < Number(rounds); round += 1) {
  const marker = join(dir, `${round}`, 'holder');
  const lock = createSystemTokenCacheLock(createNodeFileSystem(), join(dir, `${round}`, 'token-cache.json.lock'));
  await meet(round);
  const result = await lock.withLock('refresh', 30_000, async () => {
    try {
      closeSync(openSync(marker, 'wx'));
    } catch {
      together.push(round);
      return;
    }
    await pause(3);
    rmSync(marker, { force: true });
  });
  if (!result.ok) failed.push(`${round}: ${JSON.stringify(result.error)}`);
}
process.stdout.write(JSON.stringify({ together, failed }));
