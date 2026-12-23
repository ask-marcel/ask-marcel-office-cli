# Changelog

All notable changes to `ask-marcel-office-cli` from 3.0.0 are documented here.
The history of 2.8.0 and before is in the
[root changelog](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/CHANGELOG.md).

## Unreleased

- Added: `ask-marcel-office-auth login --keep-alive` renews your sign-in before it ends,
  for a program or a scheduled job. With less than 2 hours left, a browser window
  opens and closes by itself. It asks for no password: when Microsoft wants one,
  the command fails with `sign_in_needs_person`, and you run
  `ask-marcel-office-auth login --renew`.
- Fixed: a rare odd answer of Microsoft no longer ends your sign-in session early.
  The new sign-in data in that answer is now kept.
- Fixed: over MCP, a misspelled `dryRun` (for example `dry-run`) started the real
  write. Now nothing runs, and the error gives the right spelling. This is also
  true for each other unknown argument of an MCP tool.
- Changed: over MCP, `outputPath` and `outputDir` write only new files and never
  replace one.
  A text above 1 MB is refused there, and the error says to use `outputPath`.
- Fixed: a param of a command that has none (for example `get-mailbox-settings`)
  is refused in the place of ignored, and `docs` no longer crashes on a name like
  `constructor`.
- Changed: an MCP client that adds arguments of its own to each call (reported for
  n8n) is now refused, because each tool takes only the arguments that it has.
- Fixed: over MCP, the help and the errors name the arguments `dryRun`,
  `outputPath` and `outputDir`, and the tool `undo-apply`. They named the flags of
  the command line.
- Fixed: a write that gives no file (for example `create-mail-draft`) with
  `--output-path` or `--output-dir` made its change and then answered an error, so
  a second try made it again. It is now refused before anything runs, on the
  command line and over MCP.

## 3.0.0 (2026-12-22)

### Upgrade from 2.8.0

1. Install the new version: `npm i -g ask-marcel-office-cli@latest`. The program
   `ask-marcel-office` goes away, and three programs come in its place.
2. Run `ask-marcel-office-auth login` one time. Your sign-in stays in the same
   folder, `~/.ask-marcel`. This step also tells the other two programs where to
   get their tokens.
3. In your scripts and your agent files, change the program name:

   | Command | Program |
   |:--|:--|
   | `login`, `logout`, and `status` in place of `scopes-check` | `ask-marcel-office-auth` |
   | `create-mail-draft`, `create-reply-draft`, `create-forward-draft`, `update-mail-draft` and the three `convert-...-to-pdf` commands for attachments | `ask-marcel-office-write` |
   | All the other commands | `ask-marcel-office-read` |

4. Turn on the mail drafts if you use them. In 3.0.0 each command that changes
   Microsoft 365 is off after the install:
   `ask-marcel-office-write config --enable mail-drafts`.
5. If you use the MCP server, register it again. The old line
   `npx -y ask-marcel-office-cli mcp` stops with "could not determine executable
   to run", because the package now holds three programs. Each one has its own
   server. Use the lines that you need:

   | To | Command of the MCP server |
   |:--|:--|
   | Read | `npx -y -p ask-marcel-office-cli ask-marcel-office-read mcp` |
   | Write drafts and tasks | `npx -y -p ask-marcel-office-cli ask-marcel-office-write mcp` |
   | Sign in | `npx -y -p ask-marcel-office-cli ask-marcel-office-auth mcp` |

   In Claude Code, for example:
   `claude mcp add --transport stdio --scope user ask-marcel-office-read -- npx -y -p ask-marcel-office-cli ask-marcel-office-read mcp`.
   Then remove the old server: `claude mcp remove ask-marcel-office`.
   For Claude Desktop, Cursor and other clients, the
   [read README](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/README.md#mcp-server)
   has the JSON block. The tool `login` of the old server is now in the server of
   the line "Sign in", and `run-write-command` in the one of the write program.

To stay on 2.8.0, put the version in the command: `npm i -g ask-marcel-office-cli@2.8.0`,
and for the MCP server `npx -y ask-marcel-office-cli@2.8.0 mcp`. With npm 12, add
`--allow-remote=all` after `npm i -g` or `npx -y`.

### Changed

- The package holds three programs in place of one
  ([ADR 0005](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/docs/adr/0005-facade-package-ask-marcel-office-cli-3.md)).
  The commands of 2.8.0 keep their names and their options.
- A text error has a `code:` line under the `error:` line.
- The package has no library. A program that imports `ask-marcel-office-cli`
  must stay on 2.8.0.
- `update` is gone, and the programs show no notice for a new version. Update
  with `npm i -g ask-marcel-office-cli@latest`.
- Each release has one tag, `vX.Y.Z`, with the version of this package. The tag
  stands for the three programs together, which keep their own versions
  ([ADR 0007](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/docs/adr/0007-one-tag-for-the-repository.md)).

### Added

- 47 more write commands: the state of mail, To Do, Planner, calendar drafts and
  OneDrive files. Each one is off until you turn it on. Each change has a
  dry-run, and `ask-marcel-office-write undo` shows how to take it back.
- `ask-marcel-office-auth status` shows each token and the end of the sign-in
  session. It opens no browser.
- `ask-marcel-office-write update-mail-draft --comment-file` takes the text of a
  reply from a file.

### Fixed

- `npm i -g` works with npm 12, which refuses the way 2.8.0 gets its spreadsheet
  library.
- The sign-in keeps the new refresh token also when the answer of Microsoft
  holds no usable access token. Before, the next command needed a new sign-in.
- When a sign-in policy of your organization ends the session early, the error
  says that the session ended, and names the command to sign in again. Before, it
  said only that you are not signed in.
- The help of `list-planner-tasks` says that a task with no assignee can be
  absent, and names `list-plan-tasks`, which gives each task of a plan.

### Security

- `mammoth` (Word files) and `fast-xml-parser` (Office files) are at versions
  without their known advisories.
- The build uses patched versions of five packages that come with the MCP
  library: `hono`, `@hono/node-server`, `fast-uri`, `ip-address` and `qs`.

The full list of changes of each program:
[auth](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/auth/CHANGELOG.md),
[read](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/CHANGELOG.md) and
[write](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/CHANGELOG.md).
