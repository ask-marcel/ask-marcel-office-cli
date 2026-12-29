# Upgrade from 2.8.0

This page is for a person who used `ask-marcel-office-cli` 2.8.0, or who copied the
small skill of this repository. For a new install, read the [README](../README.md).

## If you used 2.8.0

The bin `ask-marcel-office` is gone. A script or a skill that calls it must
call the bin of the package that owns the command:

| Command of 2.8.0 | Bin to call now |
|:--|:--|
| `login`, `logout`, `scopes-check` (now `status`) | `ask-marcel-office-auth` |
| The mail draft commands and the `*-to-pdf` conversions | `ask-marcel-office-write` |
| All the other commands | `ask-marcel-office-read` |

`scopes-check` and `update` are gone. An MCP server that starts with
`npx -y ask-marcel-office-cli mcp` does not start any more: each program is now
[an MCP server of its own](../cli/README.md#mcp-server). The
[changelog](../cli/CHANGELOG.md) gives the steps of the upgrade and the full list of
changes. The write program also has commands that 2.8.0 did not have: its
[README](../write/README.md) lists them.

The docs of 2.8.0 stay here for its npm page: [usage](USAGE.md) and
[commands](COMMANDS.md).

## The old agent skill

For the daily plan and for work with an AI agent, see the skill repository
[`ask-marcel`](https://github.com/ask-marcel/ask-marcel).

This repository used to have a small skill with the same name. If you copied it,
open `SKILL.md` in `~/.claude/skills/ask-marcel/`, or in the skill folder of your
agent. Only if its title starts with "Answer a question", delete that folder.
With another title it is the new skill: keep it. If you also copied
`ms365-document-reader.md` into the agents folder of your agent, delete that file.
