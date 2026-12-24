/*
 * Runs the installer of the Playwright that this program uses, so the browser
 * always has the right version. It goes into our own folder (playwright-browsers.ts),
 * or into the one of PLAYWRIGHT_BROWSERS_PATH when the user has set it.
 */
import { join } from 'node:path';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { FileSystem, FolderListing, FolderSize } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { ProcessRunner } from '@ask-marcel/office-core/use-cases/ports/process-runner.ts';
import type { BrowserInstaller, BrowserInstallError, OtherBrowser } from '../use-cases/ports/browser-installer.ts';
import { BROWSERS_VARIABLE, holdsBrowsers, otherVersions, ownBrowsersFolder } from './playwright-browsers.ts';

// About 300 MB on a slow line. The person sees the progress and can stop it.
const LIMIT_MS = 60 * 60 * 1000;

export type BrowserInstallerDeps = {
  readonly fs: FileSystem & FolderListing & FolderSize;
  readonly runner: ProcessRunner;
  readonly home: string;
  readonly env: Readonly<Record<string, string | undefined>>;
  readonly playwrightCore: string | undefined;
  /** The runtime of this program: Node, Bun, or the program itself when we compiled it. */
  readonly execPath: string;
  readonly platform: NodeJS.Platform;
};

const failed = (message: string): Result<never, BrowserInstallError> => err({ type: 'install_failed', message });

const AGAIN = 'The lines above tell why. Check the network and the proxy (HTTPS_PROXY), then run `{auth-bin} install-browser` again.';

const measured = async (fs: FolderSize, folder: string, names: ReadonlyArray<string>): Promise<ReadonlyArray<OtherBrowser>> =>
  Promise.all(
    names.map(async (name) => {
      const size = await fs.sizeOf(join(folder, name));
      return { name, bytes: size.ok ? size.value : 0 };
    })
  );

export const createBrowserInstaller = ({ fs, runner, home, env, playwrightCore, execPath, platform }: BrowserInstallerDeps): BrowserInstaller => {
  const named = env[BROWSERS_VARIABLE];
  const folder = named || ownBrowsersFolder(home);
  const playwright = async (core: string, args: ReadonlyArray<string>): ReturnType<ProcessRunner['run']> =>
    runner.run(execPath, [join(core, 'cli.js'), ...args], {
      // `--with-deps` asks for the password of sudo.
      stdin: 'inherit',
      stdout: 'to-stderr',
      timeoutMs: LIMIT_MS,
      maxStdoutBytes: 0,
      env: {
        [BROWSERS_VARIABLE]: folder,
        // Two of our own installs (npm and a zip) must not delete the browser of each other.
        PLAYWRIGHT_SKIP_BROWSER_GC: '1',
        // The user asks for the download here.
        PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD: '',
        // A program that `bun build --compile` made runs a script only with this. Others pass over it.
        BUN_BE_BUN: '1',
      },
    });
  return async ({ withDeps }) => {
    if (playwrightCore === undefined) return failed('Playwright, which starts the browser, is missing beside this program. Install the program again.');
    const withLibraries = withDeps && platform === 'linux';
    // Shows the whole install command with each library, before sudo asks for a password.
    if (withLibraries) await playwright(playwrightCore, ['install-deps', '--dry-run', 'chromium']);
    const ran = await playwright(playwrightCore, ['install', ...(withLibraries ? ['--with-deps'] : []), 'chromium']);
    if (!ran.ok || ran.value.exitCode !== 0) return failed(`The browser was not installed. ${AGAIN}`);
    // The folder of the user can be a word of Playwright (`0`), so only our own is looked at.
    if (named) return ok({ folder, others: [] });
    if (!(await holdsBrowsers(fs, folder, playwrightCore))) return failed(`The installer ended, but the browser is not in ${folder}. ${AGAIN}`);
    return ok({ folder, others: await measured(fs, folder, await otherVersions(fs, folder, playwrightCore)) });
  };
};
