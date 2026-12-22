# 0007: No MCP server

- Status: accepted (2026-12-22). The code goes in the pull requests that follow this record.
- Date: 2026-12-22
- Supersedes: ADR 0001 (the MCP server layer)
- Changes: ADR 0006, decisions 3 and 6 and the paragraph on the gate, where they name an MCP tool.
  The gate itself stays, in the CLI and in the library. ADR 0003 and ADR 0005, where they count one
  MCP registration for each package.

## Context

Each of the three bins has an `mcp` argument that starts an MCP server over stdio: two tools in
auth, three in read and seven in write. ADR 0001 added this way for hosts that have no shell.

An agent that has a shell calls the bins directly, with one command and one answer. The MCP way is
a second surface for the same commands, with its own costs:

- about 3,100 lines of code and tests, and its own steps in the smoke tests
- the MCP SDK and the packages that only the SDK needs, with their security advisories
- a second set of words in each hint, refusal and description (`dryRun` or `--dry-run`, a tool or
  a flag)
- a second path for the switches of the write commands (ADR 0006), which must refuse the same calls

## Decision

The packages have no MCP server. A host calls the bins from a shell, or a program imports the
library.

- The `mcp` argument, the three servers, the gateway that they share and the MCP SDK go, before the
  first publish of version 1.0.0. So no released version of the three packages has the server, and
  its removal needs no major version.
- The gate of ADR 0006 does not change for the CLI and the library: `undo` is never refused, the
  dry-run of a command that is off passes, `ASKMARCEL_WRITE_COMMANDS` turns commands on for one
  process, and a switch file that cannot be read means that all commands are off.
- The ban on `process.stdout` outside the presenter stays, for another reason: the token helper
  prints exactly one JSON line, and the CLI prints one envelope.

This removes only the MCP server of these packages. Plugins of the skill that use a connector of
the agent harness are not affected.

## Options considered

- **Keep the server.** Rejected: the costs above. A host that has a shell does the same work with
  the bins.
- **Keep the server in one more package.** Rejected: ADR 0003 rejected this already. The command
  format becomes a public contract between packages with different versions.
- **Mark it deprecated and remove it later.** Rejected: the new packages are not on npm yet, so
  now is the one time when the removal breaks no released version.

## Consequences

- A host with no shell (a chat app with only MCP) cannot use the packages. A user who runs the
  server from an agent that has a shell must call the bins.
- `ask-marcel-office-cli` 2.4.0 to 2.8.0 on npm have the server and keep it. The changelog of the
  facade 3.0.0 says that there is no MCP server and that the programs are called from a shell.
- `help-json` and `docs` have one entry less in each package.
- Until the code is gone, the `mcp` argument still works, and the guides no longer tell how to
  set it up.

## Reversal

Before the code goes: remove this record. After: revert the commits of the removal. The pure
renderer and `runRegistryCommand` stay in the code, so a server can use them again.
