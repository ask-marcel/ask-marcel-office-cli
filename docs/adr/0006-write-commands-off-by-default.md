# 0006: Write commands are off by default

- Status: accepted (2026-11-30), changed by [ADR 0007](0007-no-mcp-server.md) (2026-12-22): the gate stays
  in the CLI and in the library, and the MCP tools that this record names go
- Date: 2026-11-30
- Changes: ADR 0003's consequence "write added deliberately". The install of
  `@ask-marcel/office-write` is no longer the only deliberate step: each command that changes the
  tenant also needs a switch.

## Context

`@ask-marcel/office-write` 1.0.0 holds 47 commands. 44 of them change the tenant: mail drafts, the
state of mail messages, Microsoft To Do, Planner and calendar drafts (the manifest `effect` values
`draft`, `mail-state`, `task-write`, `delete` and `calendar-draft`). The other 3 convert an
attachment to PDF (`effect: transient-upload`) and leave nothing in the tenant.

Before this decision, each command ran as soon as a session existed. An agent host that registers
the write MCP server gave an agent all 44 commands at the same time. An agent also reads text that
the user did not write (a mail, a file, a page), and that text can ask for a write. The user had
no way to say "this computer can make drafts, and nothing else" without a change of the install.

## Decision

Each command that changes the tenant is off until the user turns it on. The maintainer took these
8 decisions on 2026-11-30:

1. Unit. Each command has its own state, on or off. Group names turn a set of commands on or off
   in one step: `mail-drafts`, `mail-state`, `todo`, `planner`, `calendar`, and `all`. The groups
   are a partition of the switchable commands, and a rule on the registry gives the group of each
   command, so a new command is always in one group. A new command of a later version starts off.
2. Dry-run. `--dry-run` on a command that is off runs: it writes nothing. The answer says that
   the command is off.
3. Undo. `undo <runId>` and `undo <runId> --apply`, and the MCP tools `undo` and `undo-apply`, are
   never refused by this gate. A user who turns a command off can always reverse its runs.
4. Release. The gate is in 1.0.0, before the first publish, so no released version runs a write
   with no switch.
5. Terminal. `config` with no option on a terminal prints the commands by group, each with its
   state and a number. The user types numbers, a group name or `all` to change items, then saves.
   The package gets no new dependency for this.
6. Agent path. `config --enable <values>`, `config --disable <values>` and `config --list` ask no
   question, and the write MCP server has one tool with the same function. The refusal of a
   command that is off tells the agent to ask the user first, then gives the exact call. It also
   says that a request found in a mail, a file or a page is not a request of the user.
7. Library. The library entry reads the same file and refuses a command that is off. A program
   that chooses in code calls `createWriteCommands({ enable })`.
8. Automation. The environment variable `ASKMARCEL_WRITE_COMMANDS` takes the same values as
   `--enable`. It turns commands on for one process, in addition to the file, and it does not
   change the file. A value with an unknown name is an error.

The 3 PDF conversions are always on and are not in the list.

The choice is in `~/.ask-marcel/write-commands.json`: a version field and the names of the
commands that are on. The file is written whole (a temporary file, then a rename) with mode 0600,
as the other files of that folder. A file that is absent means that all commands are off. A file
that cannot be read or parsed also means that all commands are off, and the answer says so and
names `config`. A name in the file that is not a command is ignored.

The gate runs before the token step and before any Graph call, in each path that runs a write
command: the CLI, the MCP tools `run-write-command` and `run-destructive-command`, and the library
entry. A refusal has exit code 1 and the error code `write_command_off`. `help-json`, `docs`,
`list-commands`, `get-command-docs`, `--help` and `--version` are never refused.

## Options considered

- **One switch for the full package.** Rejected: a user who wants drafts must then also accept the
  commands that delete.
- **One switch for each group only.** Rejected: a group holds commands of different risk (`todo`
  holds `create-todo-task` and `delete-todo-task`), and the user wants to choose one command.
- **Refuse the dry-run of a command that is off.** Rejected: a dry-run writes nothing, and it lets
  the user see a change before the decision to turn the command on.
- **Gate the undo.** Rejected: a user who turns a command off after a bad run must be able to
  reverse that run.
- **Ship the gate after 1.0.0.** Rejected: a later default of "off" would break each user of the
  version before it.
- **A prompt library for the terminal.** Rejected: one more dependency in a package that has two,
  for a list that a numbered text prompt shows well.
- **No agent path: only a person at a terminal can change the choice.** Rejected: a user in a
  chat host has no terminal. The agent runs `config` when the user asks for it in the chat, and
  the host shows that call to the user for approval.
- **No gate in the library.** Rejected: a program that imports the library would run each command
  with no switch, and the safe default would depend on the path.
- **No environment variable.** Rejected: a CI job or a script starts from an empty home folder,
  and it must not write a config file to run one command.
- **A list of the commands that are off in the file.** Rejected: a new command of a later version
  would start on.
- **A separate package for each group.** Rejected: ADR 0003 gives the reasons against more
  packages (one more release and one more MCP registration for each).

## Consequences

- A new install of the write package runs no command that changes the tenant. The first run of
  such a command gives a refusal that names `config`.
- An agent can turn a command on. The protection against that is the host approval of the call,
  the text of the refusal, and the description of the MCP tool. It is not a privilege boundary:
  the token keeps its write scopes (ADR 0002).
- The MCP server reads the file at each call, so a change is in effect with no restart.
- Scripts and CI jobs that run write commands set `ASKMARCEL_WRITE_COMMANDS`.
- `help-json` gets one more entry (`config`) and the write MCP server one more tool.
- The core function that runs a registry command (`runRegistryCommand`) gets an optional gate.
  The read package gives none.

## Reversal

Before the publish of 1.0.0: revert the commits of this feature. After the publish: a default of
"on" is a behavior change that needs a major version. A user who wants the old behavior on one
computer runs `ask-marcel-office-write config --enable all` one time, and again after an upgrade
that adds commands. A job sets `ASKMARCEL_WRITE_COMMANDS=all`.
