import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createProcessRunnerFake } from '@ask-marcel/office-core/test-helpers/process-runner-fake.ts';
import { fakeAuthManager } from '../test-helpers/auth-manager-fake.ts';
import type { BrowserInstaller } from '../use-cases/ports/browser-installer.ts';
import { buildAuthCli } from './auth-program.ts';
import { buildAuthDeps } from './build-auth-deps.ts';

type Asked = Parameters<BrowserInstaller>[0];

const run = async (args: ReadonlyArray<string>, installBrowser?: BrowserInstaller): Promise<{ readonly out: string; readonly failed: boolean }> => {
  const written: string[] = [];
  let failed = false;
  const write = process.stdout.write;
  process.stdout.write = (text: string) => written.push(text) > 0;
  try {
    const cli = buildAuthCli({
      auth: fakeAuthManager(),
      logger: createLoggerFake(),
      fs: createFileSystemFake(),
      version: '1.0.0',
      ...(installBrowser === undefined ? {} : { installBrowser }),
      onCommandError: () => {
        failed = true;
      },
    });
    await cli.parseAsync(['node', 'ask-marcel-office-auth', ...args]);
  } finally {
    process.stdout.write = write;
  }
  return { out: written.join(''), failed };
};

describe('install-browser on the command line', () => {
  it('downloads the browser, and tells its folder and the next step with the real name of the program', async () => {
    const asked: Asked[] = [];
    const { out, failed } = await run(
      ['--output', 'json', 'install-browser'],
      async (options) => (asked.push(options), ok({ folder: '/home/robin/.ask-marcel/browsers', others: [] }))
    );
    expect(JSON.parse(out)).toEqual({
      ok: true,
      data: {
        status: 'installed',
        folder: '/home/robin/.ask-marcel/browsers',
        hint: 'Run `ask-marcel-office-auth login` to sign in. Restart a program that stays open and signs in, for example your AI app: it finds the new browser only after that. Edge and Chrome still come first when they are installed.',
      },
    });
    expect(asked).toEqual([{ withDeps: false }]);
    expect(failed).toBe(false);
  });

  it('names the browsers of other versions, and says that nothing deletes them', async () => {
    const others = [{ name: 'chromium-5', bytes: 380_000_001 }];
    const { out } = await run(['--output', 'json', 'install-browser'], async () => ok({ folder: '/x', others }));
    expect(JSON.parse(out)).toMatchObject({ data: { otherVersions: [{ name: 'chromium-5', megabytes: 381 }], hint: expect.stringContaining('nothing deletes them') } });
  });

  it('hands on --with-deps', async () => {
    const asked: Asked[] = [];
    await run(['install-browser', '--with-deps'], async (options) => (asked.push(options), ok({ folder: '/x', others: [] })));
    expect(asked).toEqual([{ withDeps: true }]);
  });

  it('fails with the reason and an exit code', async () => {
    const { out, failed } = await run(['--output', 'json', 'install-browser'], async () => err({ type: 'install_failed', message: 'Run `{auth-bin} install-browser` again.' }));
    expect(JSON.parse(out)).toMatchObject({ ok: false, error: 'Run `ask-marcel-office-auth install-browser` again.', errorCode: 'install_failed' });
    expect(failed).toBe(true);
  });

  it('fails in a program that was built with no installer', async () => {
    expect((await run(['install-browser'])).out).toContain('This program cannot install a browser.');
  });

  it('is wired to the installer of the Playwright of this package, in the home folder of the user', async () => {
    const runner = createProcessRunnerFake(() => ok({ exitCode: 1, stdout: '' }));
    const { installBrowser } = buildAuthDeps({ home: '/home/robin', env: {}, fs: createFileSystemFake(), runner });
    expect(await installBrowser({ withDeps: false })).toMatchObject({ ok: false });
    expect(runner.calls[0]?.command).toBe(process.execPath);
    expect(runner.calls[0]?.args[0]).toEndWith(join('playwright-core', 'cli.js'));
    expect(runner.calls[0]?.options.env?.['PLAYWRIGHT_BROWSERS_PATH']).toBe(join('/home/robin', '.ask-marcel', 'browsers'));
  });
});
