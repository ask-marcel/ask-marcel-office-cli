import { afterAll, expect, it } from 'bun:test';
import { mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { hostname, tmpdir } from 'node:os';
import { join } from 'node:path';

// Real processes on real files: six start at the same moment on the lock of a
// process that has ended. In 25 of 200 rounds two of them held it (review,
// 2026-12-23), and two holders can redeem one refresh token twice.

const WORKERS = 6;
const ROUNDS = Number(process.env['TOKEN_LOCK_ROUNDS'] ?? '12');
const dir = mkdtempSync(join(tmpdir(), 'token-lock-'));
afterAll(() => {
  rmSync(dir, { recursive: true, force: true });
});

it('never lets two of six processes hold the lock of a dead process', async () => {
  const ended = Bun.spawnSync([process.execPath, '--version']);
  const stale = JSON.stringify({ owner: 'dead', pid: ended.pid, host: hostname(), startedAt: Date.now(), purpose: 'refresh' });
  for (let round = 0; round < ROUNDS; round += 1) {
    mkdirSync(join(dir, `${round}`));
    writeFileSync(join(dir, `${round}`, 'token-cache.json.lock'), stale);
  }
  const script = join(import.meta.dir, '../test-helpers/token-lock-worker.ts');
  const runs = Array.from({ length: WORKERS }, (_, worker) =>
    Bun.spawn([process.execPath, script, dir, `${worker}`, `${ROUNDS}`, `${WORKERS}`], { env: { ...process.env, HOME: dir, USERPROFILE: dir }, stdout: 'pipe', stderr: 'pipe' })
  );
  const outputs = await Promise.all(runs.map(async (run) => (await new Response(run.stdout).text()) || (await new Response(run.stderr).text())));
  const seen = outputs.map((output) => JSON.parse(output) as { readonly together: ReadonlyArray<number>; readonly failed: ReadonlyArray<string> });
  expect(seen.flatMap(({ together }) => together)).toEqual([]);
  expect(seen.flatMap(({ failed }) => failed)).toEqual([]);
  const left = readdirSync(dir, { recursive: true }).filter((name) => /lock/.test(String(name)));
  expect(left).toEqual([]);
}, 120_000);
