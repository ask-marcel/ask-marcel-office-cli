# ask-marcel-office-cli

**Microsoft 365 on the command line, for AI agents.** Your agent reads mail,
calendar, Teams and files as clean markdown. One sign-in in your browser. No Azure
app registration.

[Website](https://www.ask-marcel.com) · [Guide](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/README.md) · [All commands](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/COMMANDS.md) · [Report a security problem](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/SECURITY.md)

## Install

You need Node 20 or later on macOS, Windows or Linux, a Microsoft 365 account, and a
browser on a screen. Ask your IT team first: some companies block this sign-in.

```sh
npm i -g ask-marcel-office-cli
ask-marcel-office-auth login
ask-marcel-office-read my-quick-context
```

> **Install only this name.** Do not install `@ask-marcel/office-auth`,
> `@ask-marcel/office-read` or `@ask-marcel/office-write` from npm. These names there
> belong to somebody else.

Bun can install the package too, but the programs start with Node. To see which
version you have, run `npm ls -g ask-marcel-office-cli`: the `--version` of a program
gives the version of that program only.

## Three programs

| Program | What it does |
|:--|:--|
| [`ask-marcel-office-auth`](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/auth/README.md) | Signs you in, keeps the token cache and gives the tokens to the other two programs |
| [`ask-marcel-office-read`](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/README.md) | Reads your Microsoft 365 data, and converts files and mail to markdown |
| [`ask-marcel-office-write`](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/README.md) | Writes mail drafts and calendar drafts that it never sends, changes the state of mail and the tasks of To Do and Planner, and converts attachments to PDF |

## Write commands are off

After the install, each command that changes Microsoft 365 is off. Turn on what
you want with `ask-marcel-office-write config`: the
[write README](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/README.md#turn-the-commands-on)
tells how.

## MCP server

Each program is also an MCP server. Install the package, then register the
servers that you want, for example in Claude Code:

```sh
claude mcp add --transport stdio --scope user ask-marcel-office-auth -- ask-marcel-office-auth mcp
claude mcp add --transport stdio --scope user ask-marcel-office-read -- ask-marcel-office-read mcp
claude mcp add --transport stdio --scope user ask-marcel-office-write -- ask-marcel-office-write mcp
```

With no install, use `npx -y -p ask-marcel-office-cli ask-marcel-office-read mcp`
as the command. For a client that must only read, register the read server only.

## If you used 2.8.0

The program `ask-marcel-office` is gone, and an MCP server that starts with
`npx -y ask-marcel-office-cli mcp` does not start. The
[changelog](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/cli/CHANGELOG.md)
gives the steps of the upgrade.
