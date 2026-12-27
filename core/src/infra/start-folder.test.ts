import { afterAll, describe, expect, it } from 'bun:test';
import { existsSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { ok } from '../domain/result.ts';
import { createBunProcessRunner } from './process-runner-bun.ts';
import { createProcessRunnerFake } from '../test-helpers/process-runner-fake.ts';
import type { ProcessRunOptions } from '../use-cases/ports/process-runner.ts';
import { startingAtScript, startingIn } from './start-folder.ts';

const OPTIONS: ProcessRunOptions = { stdin: 'ignore', timeoutMs: 20_000, maxStdoutBytes: 10_000 };
const OWN = { INIT_CWD: '/user', BUN_OPTIONS: '--tsconfig-override=package.json' };
const DONE = ok({ exitCode: 0, stdout: '' });
const root = realpathSync(mkdtempSync(join(tmpdir(), 'start-folder-')));
afterAll(() => rmSync(root, { recursive: true, force: true }));

const optionsWith = async (env: Record<string, string>, folder: string | undefined, more: Partial<ProcessRunOptions> = {}): Promise<ProcessRunOptions | undefined> => {
  const runner = createProcessRunnerFake(() => DONE);
  expect(await startingIn(folder, runner, '/user', env).run('bun', ['x'], { ...OPTIONS, ...more })).toEqual(DONE);
  expect(runner.calls).toMatchObject([{ command: 'bun', args: ['x'] }]);
  return runner.calls[0]?.options;
};

describe('a child that starts in the folder of its own program', () => {
  it('keeps the folder of the user in INIT_CWD, or the one that is there already, and each other option', async () => {
    expect(await optionsWith({}, '/core', { env: { A: '1' } })).toEqual({ ...OPTIONS, cwd: '/core', env: { ...OWN, A: '1' } });
    expect(await optionsWith({ INIT_CWD: '' }, '/core')).toEqual({ ...OPTIONS, cwd: '/core', env: OWN });
    expect(await optionsWith({ INIT_CWD: '/first' }, '/core')).toEqual({ ...OPTIONS, cwd: '/core', env: { ...OWN, INIT_CWD: '/first' } });
  });

  it('keeps the options that the user gives to Bun', async () => {
    expect((await optionsWith({ BUN_OPTIONS: '--smol' }, '/core'))?.env).toEqual({ ...OWN, BUN_OPTIONS: '--smol --tsconfig-override=package.json' });
  });

  it('gets the whole path of a variable that holds a relative one', async () => {
    const env = { ASKMARCEL_BROWSER_PROFILE: 'profile', NODE_EXTRA_CA_CERTS: '' };
    expect((await optionsWith(env, '/core'))?.env).toEqual({ ...OWN, ASKMARCEL_BROWSER_PROFILE: resolve('/user', 'profile') });
  });

  it.each(['/usr/bin/node', 'node.exe', 'nodejs'])('is started as it was with Node as %s, which reads no such files', async (command) => {
    const runner = createProcessRunnerFake(() => DONE);
    await startingIn('/core', runner, '/user', {}).run(command, ['x'], OPTIONS);
    expect(runner.calls).toEqual([{ command, args: ['x'], options: OPTIONS }]);
  });

  it('is started as it was when there is no such folder', async () => {
    expect(await optionsWith({}, undefined)).toEqual(OPTIONS);
  });

  it('reads no settings file of Bun in the folder of the user', async () => {
    const [user, core, mark] = [join(root, 'user'), join(root, 'core'), join(root, 'mark')];
    for (const folder of [user, core]) mkdirSync(folder);
    writeFileSync(join(user, 'mark.js'), `require('node:fs').writeFileSync(${JSON.stringify(mark)}, 'read');`);
    writeFileSync(join(user, 'bunfig.toml'), 'preload = ["./mark.js"]\n');
    writeFileSync(join(user, '.env'), 'START_FOLDER_TEST=read\n');
    writeFileSync(join(core, 'package.json'), '{}');
    const script = join(core, 'cli.js');
    writeFileSync(script, "console.log(process.env['START_FOLDER_TEST'] ?? 'nothing', process.env['INIT_CWD']);");
    const inUserFolder = {
      run: async (...[command, args, options]: Parameters<ReturnType<typeof createBunProcessRunner>['run']>) =>
        createBunProcessRunner().run(command, args, { cwd: user, ...options }),
    };
    expect(await startingIn(core, inUserFolder, user, {}).run(process.execPath, [script], OPTIONS)).toEqual(ok({ exitCode: 0, stdout: `nothing ${user}\n` }));
    expect(existsSync(mark)).toBe(false);
    // The files are real ones: a child that starts beside them reads them.
    expect(await inUserFolder.run(process.execPath, [script], OPTIONS)).toMatchObject({ value: { stdout: expect.stringContaining('read') } });
    expect(existsSync(mark)).toBe(true);
  }, 30_000);
});

describe('a child that runs a script', () => {
  it('starts in the folder of the script, and as it was when it runs a program', async () => {
    const runner = createProcessRunnerFake(() => DONE);
    const script = resolve('/auth', 'dist', 'token.js');
    const starting = startingAtScript(runner, '/user', {});
    await starting.run('/usr/bin/bun', [script, '--tier', 'basic'], OPTIONS);
    await starting.run('/opt/auth', ['token', '--tier', 'basic'], OPTIONS);
    await starting.run('/opt/auth', [], OPTIONS);
    const env = { ...OWN, BUN_OPTIONS: '--tsconfig-override=../package.json' };
    expect(runner.calls.map((call) => call.options)).toEqual([{ ...OPTIONS, cwd: resolve('/auth', 'dist'), env }, OPTIONS, OPTIONS]);
  });
});
