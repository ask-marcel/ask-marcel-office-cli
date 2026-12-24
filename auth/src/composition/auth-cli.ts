/*
 * The sign-in commands of the auth package's CLI: `login`, `status` and
 * `logout` (docs/plans/2026-10-01-package-split.md). The CLI builder
 * (`cli-shell.ts`) is core and knows no auth; `auth-program.ts` adds these
 * commands to it, so they land under the Lifecycle group and print through the
 * same output as every command.
 */
import type { Command } from 'commander';
import type { AuthLadder, LoginAuthFactory } from '../infra/auth.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { NameSource } from '@ask-marcel/office-core/use-cases/commands/bin-names.ts';
import { fillNames, fillNamesIn } from '@ask-marcel/office-core/use-cases/commands/bin-names.ts';
import { buildLoginSummary, SESSION_CANNOT_RENEW_CODE, SESSION_CANNOT_RENEW_MESSAGE } from '../use-cases/commands/login-status.ts';
import * as installBrowser from '../use-cases/commands/install-browser.ts';
import * as keepAlive from '../use-cases/commands/keep-alive.ts';
import * as login from '../use-cases/commands/login.ts';
import * as logout from '../use-cases/commands/logout.ts';
import * as status from '../use-cases/commands/status.ts';
import type { AuthError } from '../use-cases/ports/auth-session.ts';
import type { BrowserInstaller } from '../use-cases/ports/browser-installer.ts';
import type { CliOutput } from '@ask-marcel/office-core/composition/cli-shell.ts';

type AuthCliDeps = {
  readonly auth: AuthLadder;
  /**
   * Builds the AuthManager for an interactive `login` run (it may recapture
   * secondary tokens via the browser, unlike the command-path `auth`).
   * Built by `build-auth-deps.ts` for the auth bin; when omitted (tests),
   * the login action falls back to the injected `auth`, so a single fake
   * drives both `login.execute` and `getLastElevatedOutcome`.
   */
  readonly makeLoginAuth?: LoginAuthFactory;
  /** Downloads the browser of this version. `build-auth-deps.ts` builds the real one. */
  readonly installBrowser?: BrowserInstaller;
  /** The package the commands are part of: its bins fill the placeholders of their help and their reports. */
  readonly names: NameSource;
};

/**
 * `auth_cancelled` covers two very different situations and reads as only one
 * of them. Closing the sign-in window is the common case; the other is a
 * browser that launched and could never be driven, because Playwright talks to
 * it over a local DevTools (CDP) connection and an endpoint-security agent can
 * block that pipe. The second looks like a browser stuck on about:blank with no
 * sign-in page, and a bare "Authentication cancelled" sends the reader hunting
 * their own actions instead of their security software (four rounds of it on
 * 2026-09-07, against a SentinelOne policy).
 */
const AUTH_CANCELLED_MESSAGE =
  'Authentication cancelled. If you closed the sign-in window, run `login` again. If a browser opened but stayed on about:blank with no sign-in page, it launched but could not be driven: endpoint-security / EDR software blocking the local DevTools (CDP) connection is the usual cause. If you are running under Bun, try the Node install instead (`npm i -g ask-marcel-office-cli`, then `{auth-bin} login`) — some EDR policies block Bun from driving the browser but trust Node; otherwise add a security exclusion for the browser Playwright launches. Re-run with ASKMARCEL_TRACE=1 to see which browser failed and why.';

const addAuthCommands = (program: Command, output: CliOutput, deps: AuthCliDeps): void => {
  const { auth, names } = deps;
  const fill = (text: string): string => fillNames(text, names);
  const failSignIn = (error: AuthError): void => {
    if (error.type === 'auth_cancelled') output.fail(AUTH_CANCELLED_MESSAGE);
    else output.fail(error.message, error.code);
  };
  const runKeepAlive = async (loginAuth: AuthLadder): Promise<void> => {
    const kept = await keepAlive.execute(loginAuth);
    if (kept.ok) output.print(fillNamesIn(kept.value, names));
    else failSignIn(kept.error);
  };
  const loginCmd = program
    .command('login')
    .description(
      'Authenticate against Microsoft Graph via the Teams web client (cached token → refresh → browser). Already signed in? Reports all four cached tokens (basic / elevated / chatsvcagg / ic3) with their time-left and refresh route; --force re-captures every token via the browser.'
    )
    .option(
      '--force',
      'Ignore the cache and re-capture every token via the browser. Rarely needed, and NOT free: it clears the browser session first so the token grant re-fires, which deletes the 90-day "Stay signed in" cookie and usually means entering your password again. A plain `login` already re-captures the elevated (M365) token when it is missing and leaves that session intact, so reach for `--force` only when a tier is stuck and a plain `login` has not fixed it.'
    )
    .option(
      '--renew',
      'Start a new sign-in session before the current one ends. Microsoft limits the session to about 24 hours after the browser sign-in, and `status` shows its end as `session.endsAt`. It re-captures every token and a new refresh token in the browser, and keeps the browser cookies, so it usually asks for no password. A plain `login` opens no browser while the session is good. With `--force`, `--force` wins.'
    )
    .option(
      '--keep-alive',
      'Keep the sign-in alive, for a program or a scheduled job. While the sign-in session has more than 2 hours left and its tokens renew, it does nothing. Else it starts a new session in a browser window that closes by itself (the browser cookies are kept), and it waits for no person. It fails with the error code `sign_in_needs_person` when Microsoft asks for the password or the second factor, with `browser_missing` when the computer has no browser for it, and with `sign_in_not_renewed` or `browser_launch_timeout` when a later run can succeed. After a failure it opens no new window for some time (6 hours when a person is needed, else 15 minutes, and up to 1 hour when more tries fail). With `--force` or `--renew`, that option wins.'
    )
    .action(async () => {
      const flags = loginCmd.opts<{ force?: boolean; renew?: boolean; keepAlive?: boolean }>();
      const { force = false, renew = false } = flags;
      // The composition root supplies `makeLoginAuth` (a login-configured
      // manager that may recapture secondary tokens via the browser); tests
      // omit it and the injected `auth` fake drives both execute and the
      // token-status read.
      const loginAuth = deps.makeLoginAuth ? deps.makeLoginAuth() : auth;
      if (keepAlive.isAskedFor(flags)) {
        await runKeepAlive(loginAuth);
        return;
      }
      const result = await login.execute(loginAuth, { force, renew });
      if (!result.ok) {
        failSignIn(result.error);
        return;
      }
      // Slim confirmation: which tokens are available now, and where to look next.
      // The decode-only read never opens a browser. Full per-token scopes + expiry
      // live in `status`; login just points there (and to `login --force`).
      const info = await loginAuth.getTokenInfo();
      if (!info.ok) {
        output.fail(info.error.message);
        return;
      }
      if (!info.value.refreshTokenCached) {
        output.fail(SESSION_CANNOT_RENEW_MESSAGE, SESSION_CANNOT_RENEW_CODE);
        return;
      }
      const summary = buildLoginSummary({
        elevatedAvailable: info.value.elevated.available,
        chatsvcaggAvailable: info.value.chatsvcagg.available,
        ic3Available: info.value.ic3.available,
        ...(info.value.session === undefined ? {} : { session: info.value.session }),
      });
      output.print(fillNamesIn(summary, names));
    });
  loginCmd.addHelpText(
    'after',
    fill(
      [
        '',
        'Examples:      {auth-bin} login          (sign in the first time, or show all four token statuses if already signed in)',
        '               {auth-bin} login --renew  (start a new sign-in session of about 24 hours, browser cookies kept)',
        '               {auth-bin} login --keep-alive  (for a job: renew the session only when it is close to its end)',
        '               {auth-bin} login --force  (re-capture every token via the browser, ignoring the cache)',
        'Token cache:   ~/.ask-marcel/token-cache.json (access + refresh tokens, JSON, 0600).',
        'Browser data:  ~/.ask-marcel/browser-profile/ (Playwright persistent context).',
        'Scopes:        granted by Microsoft to the Teams web client (CLIENT_ID 5e3ce6c0-...);',
        '               this CLI cannot request additional scopes. To inspect the granted set,',
        '               run `{auth-bin} status`.',
        'Stuck flow:    run it again: a failed sign-in keeps the browser cookies. Only if each try fails, run',
        '               `{auth-bin} logout` first: it deletes the browser profile, and then a password is necessary.',
      ].join('\n  ')
    )
  );

  const statusCmd = program
    .command('status')
    .description(
      'Show the four cached tokens (basic, elevated, chatsvcagg and ic3) and the SharePoint token of each host. For each token, it shows if the token is available and the seconds before its expiry. It also shows the scopes, the refresh method, and the data that the token lets you read. It reads only the token cache, and it does not make a Graph call or open a browser.'
    )
    .action(async () => {
      const result = await status.execute(auth);
      if (result.ok) output.print(fillNamesIn(result.value, names));
      else output.fail(result.error.message, result.error.code, 'cli');
    });
  statusCmd.addHelpText(
    'after',
    fill(['', 'Example:       {auth-bin} status', 'Not signed in: the error code is `not_authenticated`. Run `{auth-bin} login` first.'].join('\n  '))
  );

  const logoutCmd = program
    .command('logout')
    .description('Clear the cached tokens and the browser profile so the next command forces a fresh sign-in.')
    .action(async () => {
      const result = await logout.execute(auth);
      if (result.ok) output.print({ status: 'logged_out' });
      else output.fail(result.error.type === 'auth_cancelled' ? 'Logout cancelled' : result.error.message);
    });
  logoutCmd.addHelpText(
    'after',
    fill(
      [
        '',
        'Example:       {auth-bin} logout',
        'Removes:       ~/.ask-marcel/token-cache.json (access + refresh tokens).',
        '               ~/.ask-marcel/browser-profile/, or $ASKMARCEL_BROWSER_PROFILE when set (Playwright persistent context).',
        'Next sign-in:  usually asks for your password again, since the "Stay signed in" cookie lived in the profile.',
        'Verify clean:  ls ~/.ask-marcel/  (token-cache.json and browser-profile/ should both be gone).',
      ].join('\n  ')
    )
  );

  const installCmd = program
    .command('install-browser')
    .description(
      'Download the browser for the sign-in: the Chromium that this version of the program can start (about 300 MB). Only for a computer with no Edge and no Chrome, for example a Linux server. No other command downloads a browser.'
    )
    .option('--with-deps', 'On Linux, also install the system libraries that the browser needs. It shows the libraries first, then sudo can ask for your password.')
    .action(async () => {
      const install = deps.installBrowser ?? (async () => err({ type: 'install_failed' as const, message: 'This program cannot install a browser.' }));
      const installed = await installBrowser.execute(install, { withDeps: installCmd.opts<{ withDeps?: boolean }>().withDeps === true });
      if (installed.ok) output.print(fillNamesIn(installed.value, names));
      else output.fail(installed.error.message, installed.error.type, 'cli');
    });
  installCmd.addHelpText(
    'after',
    fill(
      [
        '',
        'Examples:      {auth-bin} install-browser',
        '               {auth-bin} install-browser --with-deps  (Linux: the system libraries too)',
        'Folder:        ~/.ask-marcel/browsers/, or $PLAYWRIGHT_BROWSERS_PATH when set. No other program cleans the first one.',
        'After an update: run it again when the sign-in says that no browser is installed.',
        'Disk space:    an old version stays. To remove it, delete the folder and run the command again.',
      ].join('\n  ')
    )
  );
};

export { addAuthCommands };
export type { AuthCliDeps };
