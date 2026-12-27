import { afterAll, describe, expect, it } from 'bun:test';
import { mkdtempSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { ProcessRunOptions } from '../use-cases/ports/process-runner.ts';
import { createBunProcessRunner } from './process-runner-bun.ts';
import { createNodeProcessRunner } from './process-runner-node.ts';

const OPTIONS: ProcessRunOptions = { stdin: 'ignore', timeoutMs: 20_000, maxStdoutBytes: 10_000 };
const folder = realpathSync(mkdtempSync(join(tmpdir(), 'process-runner-folder-')));
afterAll(() => rmSync(folder, { recursive: true, force: true }));

for (const [name, create] of [
  ['Bun', createBunProcessRunner],
  ['Node', createNodeProcessRunner],
] as const) {
  describe(`the folder of a child of the ${name} runner`, () => {
    it('is the one that the caller names, and else that of this process', async () => {
      const args = ['-e', 'process.stdout.write(process.cwd())'];
      expect(await create().run(process.execPath, args, { ...OPTIONS, cwd: folder })).toEqual({ ok: true, value: { exitCode: 0, stdout: folder } });
      expect(await create().run(process.execPath, args, OPTIONS)).toEqual({ ok: true, value: { exitCode: 0, stdout: process.cwd() } });
    }, 30_000);
  });
}
