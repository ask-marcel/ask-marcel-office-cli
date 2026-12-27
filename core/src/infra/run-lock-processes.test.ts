import { describe, expect, it } from 'bun:test';
import { existsSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

/* The lock of a run between real processes, and after a process that was killed with it. */

const WORKER = join(import.meta.dir, '..', 'test-helpers', 'run-lock-worker.ts');
const WORKERS = 4;
const ROUNDS = 40;

const start = (dir: string, worker: number, rounds: number, workers: number, hold = ''): Bun.Subprocess<'ignore', 'pipe', 'inherit'> =>
  Bun.spawn([process.execPath, WORKER, dir, `${worker}`, `${rounds}`, `${workers}`, hold], { stdin: 'ignore', stdout: 'pipe', stderr: 'inherit' });

describe('the lock of a run between processes', () => {
  it('has one holder at a time, also over the lock of a killed process, and each process gets it', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'run-lock-processes-'));
    try {
      const killed = start(dir, 0, 0, 0, 'hold');
      while (!existsSync(join(dir, 'held'))) await Bun.sleep(5);
      killed.kill('SIGKILL');
      await killed.exited;
      const [left = ''] = readdirSync(join(dir, 'runs'));
      expect(left).toEndWith('00000000.1.lock');
      const text = await Bun.file(join(dir, 'runs', left)).text();
      for (let round = 1; round < ROUNDS; round += 1) writeFileSync(join(dir, 'runs', left.replace('00000000', round.toString(16).padStart(8, '0'))), text);
      const workers = Array.from({ length: WORKERS }, (_, i) => start(dir, i, ROUNDS, WORKERS));
      const answers = await Promise.all(workers.map(async (worker) => new Response(worker.stdout).json()));
      expect(answers).toEqual(Array.from({ length: WORKERS }, () => ({ together: [], failed: [] })));
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);
});
