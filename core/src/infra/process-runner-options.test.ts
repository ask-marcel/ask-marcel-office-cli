import { describe, expect, it } from 'bun:test';
import { fileURLToPath } from 'node:url';
import type { ProcessRunOptions } from '../use-cases/ports/process-runner.ts';
import { createBunProcessRunner } from './process-runner-bun.ts';
import { createNodeProcessRunner } from './process-runner-node.ts';

const OPTIONS: ProcessRunOptions = { stdin: 'ignore', timeoutMs: 10_000, maxStdoutBytes: 1024 };
// On Windows a spawn call of Bun can block for some seconds.
const LIMIT_MS = 30_000;

for (const [name, file, create] of [
  ['createBunProcessRunner', './process-runner-bun.ts', createBunProcessRunner],
  ['createNodeProcessRunner', './process-runner-node.ts', createNodeProcessRunner],
] as const) {
  describe(`${name}: the environment and the output of a child`, () => {
    it(
      'gives the child the added variable beside the ones of this process',
      async () => {
        const print = 'process.stdout.write(`${process.env["ADDED_FOR_CHILD"]} ${(process.env["PATH"] ?? process.env["Path"]) !== undefined}`)';
        expect(await create().run(process.execPath, ['-e', print], { ...OPTIONS, env: { ADDED_FOR_CHILD: 'yes' } })).toEqual({
          ok: true,
          value: { exitCode: 0, stdout: 'yes true' },
        });
        expect(process.env['ADDED_FOR_CHILD']).toBeUndefined();
      },
      LIMIT_MS
    );

    // A second program runs the adapter, so the test can read both of its streams.
    it(
      'shows the output of the child on stderr, and captures none of it, when asked',
      async () => {
        const adapter = JSON.stringify(fileURLToPath(new URL(file, import.meta.url)));
        const parent = `const { ${name} } = await import(${adapter});
          const ran = await ${name}().run(process.execPath, ['-e', 'console.log("half of it")'], { stdin: 'ignore', stdout: 'to-stderr', timeoutMs: 10000, maxStdoutBytes: 1 });
          process.stdout.write(JSON.stringify(ran));`;
        const child = Bun.spawn([process.execPath, '-e', parent], { stdout: 'pipe', stderr: 'pipe' });
        const [out, shown] = await Promise.all([new Response(child.stdout).text(), new Response(child.stderr).text()]);
        expect(JSON.parse(out)).toEqual({ ok: true, value: { exitCode: 0, stdout: '' } });
        expect(shown).toContain('half of it');
      },
      LIMIT_MS
    );
  });
}
