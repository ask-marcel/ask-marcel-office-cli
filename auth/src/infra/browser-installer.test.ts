import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { ProcessRunnerFake } from '@ask-marcel/office-core/test-helpers/process-runner-fake.ts';
import { createProcessRunnerFake } from '@ask-marcel/office-core/test-helpers/process-runner-fake.ts';
import type { ProcessRunnerError, ProcessRunResult } from '@ask-marcel/office-core/use-cases/ports/process-runner.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { BrowserInstallError, InstalledBrowser } from '../use-cases/ports/browser-installer.ts';
import { createBrowserInstaller } from './browser-installer.ts';

const HOME = join('/home', 'robin');
const CORE = join('/app', 'node_modules', 'playwright-core');
const OWN = join(HOME, '.ask-marcel', 'browsers');

type Answer = Result<InstalledBrowser, BrowserInstallError>;
type Case = {
  readonly ran?: Result<ProcessRunResult, ProcessRunnerError>;
  readonly env?: Record<string, string | undefined>;
  readonly downloaded?: boolean;
  readonly withDeps?: boolean;
  readonly playwrightCore?: string | undefined;
  readonly platform?: NodeJS.Platform;
  readonly there?: ReadonlyArray<string>;
};

const install = async (given: Case = {}): Promise<{ readonly answer: Answer; readonly runner: ProcessRunnerFake }> => {
  const { ran = ok({ exitCode: 0, stdout: '' }), env = {}, downloaded = true, withDeps = false, platform = 'linux', there = [] } = given;
  const fake = createFileSystemFake();
  const fs = {
    ...fake,
    list: async (folder: string) => (folder === OWN ? ok(there) : err({ type: 'io_failed' as const, message: 'no such folder' })),
    sizeOf: async (folder: string) => (folder === join(OWN, 'chromium-5') ? ok(380_000_001) : err({ type: 'io_failed' as const, message: 'cannot be read' })),
  };
  fs.seed(join(CORE, 'browsers.json'), '{"browsers":[{"name":"chromium","revision":"7"},{"name":"chromium-headless-shell","revision":"7"}]}');
  const runner = createProcessRunnerFake(() => {
    if (downloaded) for (const browser of ['chromium-7', 'chromium_headless_shell-7']) fs.seed(join(OWN, browser, 'INSTALLATION_COMPLETE'), '');
    return ran;
  });
  const playwrightCore = 'playwrightCore' in given ? given.playwrightCore : CORE;
  return { answer: await createBrowserInstaller({ fs, runner, home: HOME, env, playwrightCore, execPath: '/app/program', platform })({ withDeps }), runner };
};

const messageOf = ({ answer }: { readonly answer: Answer }): string => (answer.ok ? '' : answer.error.message);

describe('the download of the browser', () => {
  it('runs the installer of our own Playwright into our own folder, and shows its progress', async () => {
    const { answer, runner } = await install();
    expect(answer).toEqual(ok({ folder: OWN, others: [] }));
    expect(runner.calls).toEqual([
      {
        command: '/app/program',
        args: [join(CORE, 'cli.js'), 'install', 'chromium'],
        options: {
          stdin: 'inherit',
          stdout: 'to-stderr',
          timeoutMs: 3_600_000,
          maxStdoutBytes: 0,
          env: { PLAYWRIGHT_BROWSERS_PATH: OWN, PLAYWRIGHT_SKIP_BROWSER_GC: '1', PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD: '', BUN_BE_BUN: '1' },
        },
      },
    ]);
  });

  it('shows the system libraries before it installs them, when asked on Linux', async () => {
    const { runner } = await install({ withDeps: true });
    expect(runner.calls.map((call) => call.args.slice(1))).toEqual([
      ['install-deps', '--dry-run', 'chromium'],
      ['install', '--with-deps', 'chromium'],
    ]);
  });

  it('has no system libraries to install on another system', async () => {
    const { runner } = await install({ withDeps: true, platform: 'darwin' });
    expect(runner.calls.map((call) => call.args.slice(1))).toEqual([['install', 'chromium']]);
  });

  it('names the browsers of other versions with their size, and nothing else in the folder', async () => {
    const there = ['ffmpeg-3', 'chromium-7', 'chromium_headless_shell-7', 'chromium-5', '.links', 'notes'];
    expect((await install({ there })).answer).toEqual(
      ok({
        folder: OWN,
        others: [
          { name: 'chromium-5', bytes: 380_000_001 },
          { name: 'ffmpeg-3', bytes: 0 },
        ],
      })
    );
  });

  it('does not look for other versions in the folder of the user', async () => {
    const { answer } = await install({ env: { PLAYWRIGHT_BROWSERS_PATH: OWN }, there: ['chromium-5'] });
    expect(answer).toEqual(ok({ folder: OWN, others: [] }));
  });

  it('uses the folder that the user names, and leaves the look into it to Playwright', async () => {
    const { answer, runner } = await install({ env: { PLAYWRIGHT_BROWSERS_PATH: '/data/browsers' }, downloaded: false });
    expect(answer).toEqual(ok({ folder: '/data/browsers', others: [] }));
    expect(runner.calls[0]?.options.env?.['PLAYWRIGHT_BROWSERS_PATH']).toBe('/data/browsers');
  });

  it('uses our own folder when the variable is empty', async () => {
    expect((await install({ env: { PLAYWRIGHT_BROWSERS_PATH: '' } })).answer).toEqual(ok({ folder: OWN, others: [] }));
  });

  it.each<readonly [string, Result<ProcessRunResult, ProcessRunnerError>]>([
    ['an exit code that is not 0', ok({ exitCode: 1, stdout: '' })],
    ['an installer that does not start', err({ type: 'spawn_failed', message: 'no such file' })],
  ])('fails after %s, and names the command to run again', async (_name, ran) => {
    const failed = await install({ ran });
    expect(failed.answer).toMatchObject({ ok: false, error: { type: 'install_failed' } });
    expect(messageOf(failed)).toContain('The browser was not installed. The lines above tell why.');
    expect(messageOf(failed)).toContain('run `{auth-bin} install-browser` again');
  });

  it('fails when the installer says that all is well and the browser is not there', async () => {
    const failed = await install({ downloaded: false });
    expect(messageOf(failed)).toContain(`the browser is not in ${OWN}`);
  });

  it('starts nothing when the program has no Playwright', async () => {
    const failed = await install({ playwrightCore: undefined });
    expect(messageOf(failed)).toContain('Playwright, which starts the browser, is missing');
    expect(failed.runner.calls).toEqual([]);
  });
});
