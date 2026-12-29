<div align="center">

# ask-marcel-office-cli

### Microsoft 365 on the command line, for AI agents

![ask-marcel-office-cli: Microsoft 365 on the command line, for AI agents. A blue Marcel with a moustache and a pencil.](docs/preview.png)

Your agent reads mail, calendar, Teams and files as clean markdown.<br>
One sign-in in your browser, as yourself. No Azure app registration, no consent of an admin, no client secret.

[Website](https://www.ask-marcel.com) · [Install](#start-in-three-steps) · [npm](https://www.npmjs.com/package/ask-marcel-office-cli) · [Guide](read/README.md) · [All commands](read/COMMANDS.md)

</div>

You ask your agent: **"What is on my calendar this week?"** It runs one command and
gets short, clean text:

```console
$ ask-marcel-office-read list-calendar-view --start-date-time 2026-01-05 \
    --end-date-time 2026-01-12 --select subject,start,location
id: AAMk1
subject: Budget for the spring launch
start:
  dateTime: 2026-01-06T09:00:00
  timeZone: UTC
location:
  displayName: Room 2

id: AAMk2
subject: Planning with the print shop
start:
  dateTime: 2026-01-07T13:00:00
  timeZone: UTC
location:
  displayName: Online
```

Mail, Word, Excel, PowerPoint and PDF become markdown. This command needs no sign-in,
so you can try it with a file of yours:

```console
$ ask-marcel-office-read convert-local-file-to-markdown --path ./mail.eml
# Budget for the spring launch

**From:** Jordan Avery <jordan.avery@example.com>
**To:** Sam Rivera <sam.rivera@example.com>
**Date:** Mon, 05 Jan 2026 09:12:00 GMT

Hi Sam,

The new total is below. Can you confirm by **Friday**?

| Item | Cost |
| --- | --- |
| Design | 4,000 |
| Print | 1,500 |

Jordan
```

The data in both examples is invented.

This is a tool for developers of AI agents: Claude Code, Cursor, any MCP client or
your own loop. Do you want a teammate for your office work, with no terminal?
Go to [Ask Marcel](https://github.com/ask-marcel/ask-marcel).

## Start in three steps

You need Node 20 or later on Windows, macOS or Linux, a Microsoft 365 account, and
a browser on a screen. Ask your IT team first: some companies block this sign-in.

**1. Install the three programs.**

```sh
npm i -g ask-marcel-office-cli
```

> [!WARNING]
> Install only `ask-marcel-office-cli`. On npm, the names `@ask-marcel/office-auth`,
> `@ask-marcel/office-read` and `@ask-marcel/office-write` belong to somebody else.

**2. Sign in.** Edge or Chrome opens on the normal Microsoft page. To sign out later, run
`ask-marcel-office-auth logout`.

```sh
ask-marcel-office-auth login
```

**3. Read.** The first command shows who you are and where your mail, calendar and
files are. The second lists your meetings of the next 7 days.

```sh
ask-marcel-office-read my-quick-context
ask-marcel-office-read list-calendar-view --start-date-time today --end-date-time +7d
```

Now connect your agent. If it can run commands, tell it to start with
`ask-marcel-office-read help-json --terse`: that lists what it can do. If it is an MCP
client, [register the server](read/README.md#mcp-server).
Microsoft asks you to sign in again after about 24 hours.

## What it does

One install gives three programs. Each one is a command line and an MCP server.

| Program | What it does | Docs |
|:--|:--|:--|
| `ask-marcel-office-auth` | Signs you in, and keeps the sign-in on your computer | [Guide](auth/README.md) · [Usage](auth/USAGE.md) · [Commands](auth/COMMANDS.md) |
| `ask-marcel-office-read` | Reads Outlook, calendar, OneDrive, SharePoint, Teams, Excel, OneNote, To Do, Planner and people. Turns Word, Excel, PowerPoint, PDF and mail into markdown | [Guide](read/README.md) · [Usage](read/USAGE.md) · [Commands](read/COMMANDS.md) |
| `ask-marcel-office-write` | Prepares mail and calendar drafts. Changes mail folders and flags, tasks and OneDrive files. Converts attachments to PDF | [Guide](write/README.md) · [Usage](write/USAGE.md) · [Commands](write/COMMANDS.md) |

## What it never does

- **It never sends a mail, and it invites nobody to a meeting.** A draft waits until you send it.
- **The read program changes nothing** in your Microsoft 365.
- **It changes nothing before you say so.** The commands that change something are
  off until you turn them on with `ask-marcel-office-write config`
  ([how](write/README.md#turn-the-commands-on)). Each has a dry run and an undo. One exception: a PDF conversion puts a copy in your OneDrive for
  a moment, then removes it.
- **It sends us nothing.** We have no server and no usage data. The programs talk to
  Microsoft, and ask npm for the latest version. Your agent sends what it reads to
  its own AI company.

## More

- [How it compares](read/README.md#the-difference-in-practice) with Microsoft Graph and other tools
- [Upgrade from 2.8.0, or remove the old skill](docs/UPGRADE-FROM-2.8.0.md)
- [Servers with no screen, and what comes later](docs/ROADMAP.md)
- [Contribute](CONTRIBUTING.md) · [Changelog](cli/CHANGELOG.md) · [Questions and requests](https://github.com/ask-marcel/ask-marcel-office-cli/issues)
- [Report a security problem](SECURITY.md) in private

## The Ask Marcel family

| Repository | For whom | What it is |
|:--|:--|:--|
| [ask-marcel](https://github.com/ask-marcel/ask-marcel) | Everybody: start here | The teammate who prepares your Microsoft 365 work |
| **ask-marcel-office-cli** | Developers of AI agents | Microsoft 365 on the command line, for AI agents |
| [ask-marcel-office-sync](https://github.com/ask-marcel/ask-marcel-office-sync) | Developers, power users | Your Microsoft 365 as Markdown files, on your computer |
| [ask-marcel-landing-page](https://github.com/ask-marcel/ask-marcel-landing-page) | Contributors | The website [www.ask-marcel.com](https://www.ask-marcel.com) |

## License

[MIT](LICENSE) © vdelacou
