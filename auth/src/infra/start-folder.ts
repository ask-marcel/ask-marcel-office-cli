import type { ProcessRunner } from '@ask-marcel/office-core/use-cases/ports/process-runner.ts';

/*
 * The installer of Playwright runs with this program as its runtime. When that
 * runtime is Bun, it reads the settings files of Bun (`bunfig.toml`, `.env`) in
 * the folder where it starts, which can be any folder of the user. So it starts
 * in the folder of Playwright. INIT_CWD keeps the folder of the user: from it,
 * Playwright takes a relative PLAYWRIGHT_BROWSERS_PATH.
 *
 * Bun also follows the nearest `tsconfig.json` or `jsconfig.json` above a script,
 * which can be the one of a project that holds this program. BUN_OPTIONS names
 * another file in its place, for the installer and for each script that it starts:
 * the `package.json` of Playwright, which has no such settings. Node reads neither.
 */
const NO_PROJECT_SETTINGS = '--tsconfig-override=package.json';

/** The runner, with each child started in `folder`; the runner itself when there is no folder. */
export const startingIn = (folder: string | undefined, runner: ProcessRunner, userFolder: string, env: Readonly<Record<string, string | undefined>>): ProcessRunner => {
  if (folder === undefined) return runner;
  const own = { INIT_CWD: env['INIT_CWD'] || userFolder, BUN_OPTIONS: [env['BUN_OPTIONS'], NO_PROJECT_SETTINGS].filter(Boolean).join(' ') };
  return {
    run: async (command, args, options) => runner.run(command, args, { ...options, cwd: folder, env: { ...own, ...options.env } }),
  };
};
