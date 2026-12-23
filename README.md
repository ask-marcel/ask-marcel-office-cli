<div align="center">

# ask-marcel-office

### The Microsoft 365 command line built for AI agents

**One sign-in. No Azure app registration. Every document as clean markdown.**

Outlook · OneDrive · SharePoint · Calendar · Excel · Teams · Planner · To Do · OneNote · People

[Packages](#the-three-packages) · [Install](#install) · [Agent skill](#the-agent-skill) · [Roadmap](#roadmap) · [Develop](#develop)

</div>

---

ask-marcel-office gives a tool-calling agent (Claude Code, Cursor, Cline, an MCP
host or your own loop) access to your Microsoft 365 data through Microsoft
Graph. You sign in one time, in a browser, as yourself. You do not need an Azure
app registration, the consent of a tenant admin or a client secret. Office
files, PDF files and mail become clean markdown, so the agent can read them.

The project is one npm package, `ask-marcel-office-cli`, with three programs.
Each program has its own folder here, its own MCP server and its own docs.
An agent that has a shell calls the programs from it.

## The three packages

| Folder | Program | What it does | Do you need it? | Docs |
|:--|:--|:--|:--|:--|
| `auth/` | `ask-marcel-office-auth` | Signs you in, keeps the token cache and gives the tokens to the other two packages. | Yes | [README](auth/README.md) · [USAGE](auth/USAGE.md) · [COMMANDS](auth/COMMANDS.md) |
| `read/` | `ask-marcel-office-read` | Reads mail, calendar, OneDrive and SharePoint, Teams and chats, users, Excel, OneNote, To Do and Planner. Converts files and mail to markdown. It cannot change your tenant. | Yes | [README](read/README.md) · [USAGE](read/USAGE.md) · [COMMANDS](read/COMMANDS.md) |
| `write/` | `ask-marcel-office-write` | Writes mail drafts and calendar drafts and never sends them. Changes the state of mail, and the tasks of To Do and Planner. Each change has a dry-run and an undo. Converts mail, group post and calendar attachments to PDF through a temporary OneDrive file. | Only to change your tenant or to convert to PDF | [README](write/README.md) · [USAGE](write/USAGE.md) · [COMMANDS](write/COMMANDS.md) |

Start with the [read package README](read/README.md). It shows what an agent
can do with your Microsoft 365 data.

`ask-marcel-office-cli` installs the three programs in one step
([README](cli/README.md)). The folders have package names of the form
`@ask-marcel/office-...`. On npm these names belong to somebody else: do not
install them.

## Install

```sh
npm i -g ask-marcel-office-cli
ask-marcel-office-auth login
ask-marcel-office-read my-quick-context
```

Each write command that changes Microsoft 365 is off after the install. Turn on
the commands that you want with `ask-marcel-office-write config`: the
[write package README](write/README.md#turn-the-commands-on) tells how.

The programs need Node 20 or later, on macOS, Windows or Linux. Bun can
install the package too, but the programs start with Node. Each README shows how to register the MCP server of its program.

## If you used 2.8.0

The bin `ask-marcel-office` is gone. A script or a skill that calls it must
call the bin of the package that owns the command:

| Command of 2.8.0 | Bin to call now |
|:--|:--|
| `login`, `logout`, `scopes-check` (now `status`) | `ask-marcel-office-auth` |
| The mail draft commands and the `*-to-pdf` conversions | `ask-marcel-office-write` |
| All the other commands | `ask-marcel-office-read` |

`scopes-check` and `update` are gone. The [changelog](cli/CHANGELOG.md) gives the
steps of the upgrade and the full list of changes. The write program also has
commands that 2.8.0 did not have: its [README](write/README.md) lists them.

## The agent skill

For the daily plan and for work with an AI agent, see the skill repository
[`ask-marcel`](https://github.com/ask-marcel/ask-marcel).

This repository used to have a small skill with the same name. If you copied it,
open `SKILL.md` in `~/.claude/skills/ask-marcel/`, or in the skill folder of your
agent. Only if its title starts with "Answer a question", delete that folder.
With another title it is the new skill: keep it. If you also copied
`ms365-document-reader.md` into the agents folder of your agent, delete that file.

## Roadmap

The sign-in drives a real browser, so it does not work in a sandbox with no
browser, such as a normal chat. A server with no screen can sign in through a
virtual screen ([auth usage guide](auth/USAGE.md#a-linux-server-with-no-screen)),
and the read and write programs can take a token from `ASKMARCEL_TOKEN_BASIC` or
`ASKMARCEL_TOKEN_COMMAND`, with no browser.

- Long term, not started: a sign-in with the client id and the client secret of
  an app, with no browser. Each organization would register its own app, and an
  administrator would give it its rights. The app would then act as itself, not
  as you.

## Develop

Set up a checkout one time. The second command switches on the commit hooks
(`.githooks/`); `bun install` warns while they are off.

```sh
bun install
git config core.hooksPath .githooks
```

- [CONTRIBUTING.md](CONTRIBUTING.md): the workspace, the commands of each
  folder, the pre-commit hook and the CI jobs.
- [QA playbook](docs/QA-PLAYBOOK.md): the full health check of the command
  surface before a release.
- [The package split plan](docs/plans/2026-10-01-package-split.md) and the
  [architecture decision records](docs/adr/).
- Questions, requests and pull requests: the
  [issues page](https://github.com/ask-marcel/ask-marcel-office-cli/issues).

## License

MIT © Vincent Delacourt
