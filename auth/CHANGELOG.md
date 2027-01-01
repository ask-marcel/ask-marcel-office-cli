# Changelog

All notable changes to `@ask-marcel/office-auth` are documented here. The history
before the package split is in the root `CHANGELOG.md` (`ask-marcel-office-cli`
2.8.0 and before).

## Unreleased

### Fixed: a full disk does not end the sign-in

- Before the program asks Microsoft for a new token, it makes sure that the sign-in can be
  saved: it holds room on the disk, and the save can use it. With no room, Microsoft is
  not asked, the sign-in stays as it was, and the error is `token_cache_unwritable`.
- `login` opens no browser window when the new sign-in could not be saved.
- A full disk normally leaves no lock behind, so the next call does not wait for a process
  that is not there.
- `logout` also removes the temporary files that a killed program left beside the sign-in.

## 1.2.1

### Fixed: settings files in your folder do not count for a child program

- With Bun as the runtime, `install-browser` starts the installer of Playwright in the
  folder of Playwright, so that settings files of Bun in your own folder do not count for
  it. A relative `PLAYWRIGHT_BROWSERS_PATH` is still taken from your folder. On Node
  nothing changes: it reads no such files.
- A compiled program uses only the Playwright beside it, for the sign-in and for
  `install-browser`. When none is there, it says so.
- The programs that `scripts/deploy-local.ts` compiles read no `.env` and no
  `bunfig.toml`. Give a value to them in the environment.
- When you start the npm package itself with Bun (`bun dist/cli.js`), Bun still reads
  `bunfig.toml` and `.env` in the folder where you start it, before our program runs.
  Use Node, or start it in a folder of your own.

## 1.2.0

### Added: a browser of its own, with `install-browser`

- On a computer with no Edge and no Chrome, `install-browser` downloads a browser for
  the sign-in into a folder that no other program cleans. `PLAYWRIGHT_BROWSERS_PATH`
  wins when it is set. A browser in the shared folder of Playwright still works.
- When no browser is there, the sign-in fails with the new error code
  `browser_missing`, and the error names this command. `login --keep-alive` gives this
  code too, and does not count it as a failed try.
- After the install, restart a program that stays open and signs in, for example your
  AI app. It finds the new browser only after that.
- An Edge or Chrome that is installed but does not start now gives its own reason, and
  not that of the browser that was tried last.
- The browsers of old versions stay on the disk. The command names them with their
  size.

### Changed: `logout` and `login` are shown as two commands

- Two messages joined them with `&&`, which the PowerShell 5.1 of Windows refuses.

### Fixed: two programs could hold the lock of the token cache at once

- When several programs started at the same moment after one of them was killed,
  two could take the lock, use the same refresh token, and end the sign-in. A
  lock is now removed by one program only, and it has its content from its first
  moment.
- After the update, stop and start each program that uses the sign-in, also the MCP
  servers. An old program beside a new one still has the fault.
- A file that stops the removal of an old lock counts for 10 minutes at most, and
  the error `sign_in_in_progress` names it.

## 1.1.0

### Added: a sign-in that keeps itself alive

`login --keep-alive` (and `keepAlive` on the MCP `login` tool) is for a program
or a scheduled job.

- While the session has more than 2 hours left and its tokens renew, it does
  nothing. Else it starts a new session in a browser window that closes by
  itself. It keeps the browser cookies. It waits 90 s at most for the token of
  Microsoft, not 5 minutes. The whole try has a limit of 4 minutes. At that limit
  it closes the browser, also when a page hangs, and the close can take 35 s more.
- The start of the browser gets 2 minutes at most in such a try, also with a
  higher `ASKMARCEL_LAUNCH_TIMEOUT_MS`.
- With no network, or when the service of Microsoft is down, it opens no window. It
  ends with `sign_in_not_renewed`, and the run does not count as a failed try.
- When Microsoft or the organization asks for the password or the second factor,
  it fails with the error code `sign_in_needs_person`. A try that failed for
  another reason has `sign_in_not_renewed` or `browser_launch_timeout`.
- After a failure it opens no new window for 6 hours (a person is needed) or
  15 minutes (another reason). More failures in a row make the 15 minutes longer,
  up to 1 hour. When the page was not of Microsoft, one more try comes before the
  session ends. The next new session ends that pause. The token cache keeps the
  time of the try (`silent_try`, optional), and it is saved before the window
  opens.
- When two processes run it at the same time, only one opens a window. The other
  one waits for its end.
- The message of a failure names no folder of the computer.

### Changed: the MCP tools refuse an unknown argument

- `login` and `status` refuse an argument that they do not have, before a sign-in
  starts, and name the right spelling. `tools/list` shows
  `additionalProperties: false`.

### Fixed: an odd answer of Entra could cost the session

- An answer with a new refresh token and an access token that is null or no text
  was refused before the new refresh token was saved. It is now saved first.
- A lifetime that is written as text (`"3600"`) is now read as a number. One that
  is no number no longer costs the new refresh token.
- An empty refresh token in a good basic answer took the place of the good one.

### Fixed: a lock file that could keep a program busy for ever

- When the lock file of the token cache was a link to a missing file, or could
  not be removed, a command tried again without a pause and without an end. It
  now waits between two tries and stops at its time limit.

## 1.0.0

### Fixed: a new refresh token was lost when the answer held no usable token

Entra takes a refresh token one time and gives a new one with each answer. When
the access token of the answer was unusable, the basic, Teams chat and guest
redemptions stopped before they saved the new refresh token. The cache then held
a used-up one, and the next command needed a new sign-in. Each redemption now
saves the new refresh token also when the access token is unusable, as the
SharePoint redemption does.

### Fixed: a slow browser start deleted the "Stay signed in" cookie

When the browser needed more than 15 s to start, a plain `login` ran the forced
sign-in next. The forced sign-in clears the browser cookies, and with them the
"Stay signed in" cookie of 90 days. The next sign-in then needed a password.
On 2026-12-14, on a Linux server with less than 1 GB of free memory, a plain
`login` cleared the cookies two times in 8 hours. In a later run there, the
browser did not start in 15 s, and two browsers competed for the same profile.

- The browser has 60 s to start. The limit is for all the browsers that the
  sign-in tries. `ASKMARCEL_LAUNCH_TIMEOUT_MS` sets another limit.
- Playwright gets the same limit, so it stops a browser that is too slow. Before,
  the late browser opened, stayed open, and kept the process alive.
- A browser that does not start in time ends the sign-in with the error code
  `browser_launch_timeout`. `login` does not start a second browser. Before,
  `login --renew` reported "Authentication cancelled" for this.
- When the elevated capture of a plain `login` fails for another reason, the full
  capture that follows keeps the cookies. Now only `login --force` clears them.
- The error texts of a slow browser and of a page with no token say that the
  sign-in is kept, and tell you to try again. They give `logout` last, with its
  cost: a password is then necessary.

### Added: the sign-in on a Linux server with no screen

USAGE.md tells how to sign in on a Linux server with no screen: the Chromium of
the Playwright version that the package uses, a virtual screen (Xvfb), a VNC
viewer through an SSH tunnel for the first sign-in, and `login --renew` under
`xvfb-run` from cron. The steps come from one Ubuntu server. The CI does not
test Linux.

### Fixed: a session that a policy of the organization ended had no cause

Some organizations ask for a new sign-in after a few hours. Entra then refuses
the refresh token with `AADSTS70043`, and the CLI reported only
`not_authenticated`, the same as for a token that was never captured.

- The error now says that the sign-in session ended, as for `AADSTS700084`: the
  line of the token helper has `"cause":"session_ended"`, the message names the
  code that Entra gave, and the remedy is a plain `login`.
- The texts say that a policy of the organization can make the session shorter
  than about 24 hours. `session.endsAt` does not know such a policy, so it can
  be later than the real end.
- For the same reason a plain `login` can open no browser after such a refusal.
  The error then points to `login --renew`, which always opens one.

### Added: the end of the sign-in session of about 24 hours

On 2026-11-19 Entra refused the refresh token 24 hours after the browser
sign-in (`AADSTS700084`). A renewal does not move that limit. `status` still
showed `refresh: automatic`, and the errors did not name the cause.

- The token cache keeps the time of the browser sign-in that gave the refresh
  token (`signed_in_at`, optional). A redemption does not change it. A cache
  with no time still loads.
- `status` and the answer of `login` give `session`: `endsAt` and
  `endsInSeconds`, or a `reason` when the end is not known. After the end,
  `basic`, `chatsvcagg` and `ic3` show `refresh: interactive`, and the hint
  tells you to run a plain `login`.
- When Entra refuses the refresh token with `AADSTS700084`, the error says that
  the sign-in session ended and that a plain `login` starts a new one. The
  error codes stay. The line of the token helper adds
  `"cause":"session_ended"`. The end that the CLI predicts never stops a
  redemption.
- New option `login --renew` (and `renew` on the MCP `login` tool): the browser
  capture with the cookies kept, which starts a new session. With `--force`,
  `--force` wins. A plain `login` past the predicted end runs the same capture.

### Fixed: a session with no refresh token

On 2026-11-18 the token cache held no refresh token after a sign-in. No tier
could renew itself, no log event told why, a plain `login` reported a good
session, and `status` promised a self-heal.

- A sign-in that captures no refresh token keeps the refresh token of the same
  account that the cache holds. The warn event `auth.refresh.not_captured` tells
  if it kept one.
- A self-heal that has no refresh token to redeem writes the warn event
  `auth.refresh.redeem_skipped` with the tier. No event holds a token or a
  tenant id.
- A plain `login` captures every tier and a new refresh token in the browser
  when the cache holds no refresh token, or when the headless refresh of
  `chatsvcagg` or `ic3` failed. It keeps the browser cookies. Only
  `login --force` clears them, also for the sign-in of a session with no usable
  token.
- `login` fails with the error code `session_cannot_renew` when the cache holds
  no refresh token after the sign-in. The message tells you to run
  `login --force`.
- `status` shows `refreshToken: cached` or `refreshToken: missing`. With
  `missing`, the `basic`, `chatsvcagg` and `ic3` tiers show
  `refresh: interactive`, and the hint promises no self-heal.

### Changed since ask-marcel-office-cli 2.8.0

If you used the sign-in of `ask-marcel-office-cli` 2.8.0, these changes apply
to you:

- The bin is `ask-marcel-office-auth`, not `ask-marcel-office`. Run
  `ask-marcel-office-auth login` to sign in.
- `scopes-check` is gone. Use `ask-marcel-office-auth status`, which shows the
  four cached tokens with no Graph call and no browser.
- `token` is new: the token helper of the read and write packages.
- `update` is gone. Update with `npm i -g ask-marcel-office-cli@latest`.
- The MCP server of this package has two tools, `login` and `status`. The
  commands of Microsoft Graph are on the read and write servers.
- A text error has a `code:` line under the `error:` line.
- A token endpoint answer that is not a token gives a normal error, not a
  crash, and the refresh token in the cache does not change.
- The library exports `resolveAuthPaths`, `AuthPaths` and `Result` only. The
  library of 2.8.0 (`createAuthManager`, `buildDeps` and the ports) is not in
  this package.

### Added: sign-in, the token helper and the MCP server

The code of the sign-in moved here from `ask-marcel-office-cli` 2.8.0 (phase 4
of the package split). `login` and `logout` answer as in 2.8.0, with the auth
bin and the auth package in place of the old names. `status` and `token` are
new: 2.8.0 had `scopes-check` and no token helper.

- The bin `ask-marcel-office-auth` with `login`, `logout`, `status`, `docs`,
  `help-json` and `mcp`. `help-json` lists these six commands only.
- `token`, the token helper of `@ask-marcel/office-read` and
  `@ask-marcel/office-write`. It prints one JSON line (`accessToken`,
  `expiresOn`, and `region` for the chat tiers) or one error line, and it never
  opens a browser when no person is at the terminal. `dist/token.js` is the same
  helper as a small entry without commander or winston.
- The locator file. Each CLI and MCP run writes `~/.ask-marcel/token-helper.json`
  with the path of `dist/token.js`, so the read and write packages find the
  helper without a PATH search.
- `mcp`, the MCP server `ask-marcel-office-auth` with two tools, `login` and
  `status`. No tool result holds a token. `logout` is for a terminal only.
- The library exports `resolveAuthPaths` and the type `AuthPaths`: the paths of
  the token cache and the browser profile under a home folder, the same paths
  that the bin uses.
- Runtime dependency: `playwright` (the browser sign-in). The bundle keeps it
  external.

### Changed: the install hints name this package

The text of a cancelled sign-in and the elevated `launch_timeout` text tell you
to install the auth package again. The browser session wipe line names
`ask-marcel-office-auth login`.

### Added: the package skeleton

The workspace folder, its checks and its build. The bin answers `--version`;
the library exports the `Result` type. No command yet.
