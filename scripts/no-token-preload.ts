/*
 * No real sign-in in `bun test`.
 *
 * The clients get a token from the token helper of the auth package, a program of its own, with its own network:
 * `scripts/no-network-preload.ts` cannot stop it. On a computer with a sign-in, a test that forgets one fake would
 * start it, read the mail and the files of a real person, and write in the sign-in folder. So no test can get a token
 * here, whatever it forgets.
 *
 * Wired two times: in each `bunfig.toml` under `[test] preload`, for each `bun test` here and in CI, and as `--preload`
 * in the command of each `stryker.conf.json`, because the sandbox of the mutation tests has no `bunfig.toml`.
 *
 * - The token helper is a program that does not exist, so its start fails. The locator looks at this variable first,
 *   and only without it at the file in the sign-in folder and at the PATH.
 * - The variables that hold a token are gone.
 * - The browser profile of the sign-in is one that does not exist, so a browser that a test starts is signed in nowhere.
 * - HOME names a folder that does not exist. This holds for a program that gets `process.env`. It does not change
 *   `homedir()`: Bun reads the home folder at its start. So a test gives `home` to each part that takes it.
 */
import { tmpdir } from 'node:os';
import path from 'node:path';

// Not made: a folder that is not there is empty, and a run that is killed leaves nothing.
const home = path.join(tmpdir(), `ask-marcel-no-home-${process.pid}`);

for (const name of Object.keys(process.env)) if (name.startsWith('ASKMARCEL_TOKEN_')) delete process.env[name];
process.env['ASKMARCEL_TOKEN_COMMAND'] = path.join(home, 'no-token-helper');
process.env['ASKMARCEL_BROWSER_PROFILE'] = path.join(home, 'no-browser-profile');
process.env['HOME'] = home;
process.env['USERPROFILE'] = home;
