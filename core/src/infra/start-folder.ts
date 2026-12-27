import { basename, dirname, isAbsolute, resolve } from 'node:path';
import type { ProcessRunner } from '../use-cases/ports/process-runner.ts';

/*
 * Two of our children run a script with a runtime: the installer of Playwright,
 * and the token helper of an auth package that is not compiled. When that runtime
 * is Bun, it reads the settings files of Bun (`bunfig.toml`, `.env`) in the folder
 * where it starts, which can be any folder of the user. So such a child starts in
 * the folder of its script. INIT_CWD keeps the folder of the user: from it,
 * Playwright takes a relative PLAYWRIGHT_BROWSERS_PATH. The other variables that
 * can hold a relative path are made whole.
 *
 * Bun also follows the nearest `tsconfig.json` or `jsconfig.json` above a script,
 * which can be the one of a project that holds this program. BUN_OPTIONS names
 * another file in its place, for the child and for each script that it starts: the
 * `package.json` of the package of the script, which has no such settings.
 *
 * Node reads none of these files, so a child of Node starts as before.
 */
export type StartPlace = { readonly folder: string; readonly packageJson: string };

type Env = Readonly<Record<string, string | undefined>>;

const PATHS: ReadonlyArray<string> = ['ASKMARCEL_BROWSER_PROFILE', 'NODE_EXTRA_CA_CERTS'];

const isNode = (command: string): boolean => /^node(?:js)?(?:\.exe)?$/i.test(basename(command));

const wholePaths = (env: Env, userFolder: string): Readonly<Record<string, string>> =>
  Object.fromEntries(
    PATHS.flatMap((name) => {
      const path = env[name];
      return path ? [[name, resolve(userFolder, path)]] : [];
    })
  );

const startingWhere = (placeOf: (args: ReadonlyArray<string>) => StartPlace | undefined, runner: ProcessRunner, userFolder: string, env: Env): ProcessRunner => ({
  run: async (command, args, options) => {
    const place = isNode(command) ? undefined : placeOf(args);
    if (place === undefined) return runner.run(command, args, options);
    const bunOptions = [env['BUN_OPTIONS'], `--tsconfig-override=${place.packageJson}`].filter(Boolean).join(' ');
    const own = { ...wholePaths(env, userFolder), INIT_CWD: env['INIT_CWD'] || userFolder, BUN_OPTIONS: bunOptions };
    return runner.run(command, args, { ...options, cwd: place.folder, env: { ...own, ...options.env } });
  },
});

/** The runner, with each child started in the folder of a package; as it was when there is no folder. */
export const startingIn = (folder: string | undefined, runner: ProcessRunner, userFolder: string, env: Env): ProcessRunner =>
  startingWhere(() => (folder === undefined ? undefined : { folder, packageJson: 'package.json' }), runner, userFolder, env);

/** The runner, with a child that runs a script started in the folder of that script, which lies one folder below its package. */
export const startingAtScript = (runner: ProcessRunner, userFolder: string, env: Env): ProcessRunner =>
  startingWhere(([script = '']) => (isAbsolute(script) ? { folder: dirname(script), packageJson: '../package.json' } : undefined), runner, userFolder, env);
