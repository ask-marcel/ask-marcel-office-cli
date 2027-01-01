# Changelog

All notable changes to `ask-marcel-office-cli` from 3.0.0 are documented here.
The history of 2.8.0 and before is in the
[root changelog](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/CHANGELOG.md).

## 3.4.0 (2027-01-01)

**Your agent now reads the transcript of a recorded Teams meeting, with the times and the speaker
names that Teams gives.**

### What you get

- **The words of a meeting, ready for your agent.** Give the link of the recording to the new
  command `download-meeting-transcript`. The answer is markdown, with the time and the
  speaker name that Teams gives at each paragraph. So your agent can write the summary, list the
  decisions, or find the moment when somebody promised something.
- **Easy to read, also when one person talks for a long time.** A new paragraph starts when the
  speaker changes, and about each minute when one person talks on.
- **The usual links work.** The command takes the link from the chat, a sharing link
  or the address of the recording in Stream. `--language` takes another language. `--format vtt`
  gives a subtitle file, which can come without speaker names.
- **Your company stays in control.** You confirm one time that your company allows apps to read
  transcripts. The command gives a transcript only when you may also edit and download the
  recording. If not, it says who to ask.
- **A full disk no longer costs you the sign-in.** The program makes sure that it can save a new
  sign-in before it asks Microsoft for it. When there is no room, your sign-in stays as it was,
  and the message says that Microsoft was not asked for a new one.
- **Clearer errors.** Some refusals of Microsoft looked like a network error. They now show their
  real status.

Each command and each option of 3.3.1 stays.

### How to update

1. Install the new version: `npm i -g ask-marcel-office-cli@latest`. Your sign-in stays, and so
   do the write commands that you turned on.
2. Restart all programs that use Ask Marcel, also your AI app with its MCP servers.

Then try it:

```sh
ask-marcel-office-read download-meeting-transcript --url "<link of the recording>"
```

The first time, it tells you what to ask the IT team of your company, and how to confirm it.

### Good to know

- The meeting needs a recording with a transcript, in your own organization.
- People who share one microphone in a room can all have one name, as in Teams.
- The command is experimental, because it uses an address that Microsoft does not document.
  [All details of the command](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/CHANGELOG.md)
- Your AI agent sends the text that it reads to the company behind its AI model. We receive
  nothing.

All changes: [read 1.3.0](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/CHANGELOG.md),
[auth 1.2.2](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/auth/CHANGELOG.md) and
[write 1.3.2](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/CHANGELOG.md).

## 3.3.1 (2026-12-30)

Each command and each option of 3.3.0 stays. This version repairs two faults: an automatic
mail that kept the read program busy without an end, and the line above the quoted mail
in a reply draft.

### Upgrade from 3.3.0

1. Install the new version: `npm i -g ask-marcel-office-cli@latest`. Your sign-in
   stays, and so do the write commands that you turned on.
2. Restart all programs that use Ask Marcel, also your AI app with its MCP servers.

### Added

- When the HTML of a mail or a page is too large or too deeply nested for markdown, the
  answer has `simplified: true`. The text is then plain text with a note above it, without
  its links and pictures. The field is also there when the conversion failed. It is in
  `convert-mail-to-markdown`, and for an `.html`, `.eml` or `.msg` file in the commands that
  convert one file: a local file, a mail attachment or a file of OneDrive and SharePoint.
  When the text is full markdown, the field is left out.

### Fixed

- A mail with tables inside tables, such as a long automatic notice, was not ready after
  two minutes. Invented mails of 3 MB like it now take less than a second. The text of
  ordinary mails is the same.
- `update-mail-draft --comment` and `--comment-file` removed the line that Outlook draws
  above the quoted mail. The line now stays. A draft that lost its line with an older
  version does not get it back.

The full list of changes of each program:
[read 1.2.2](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/CHANGELOG.md) and
[write 1.3.1](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/CHANGELOG.md).
Auth stays at 1.2.1.

## 3.3.0 (2026-12-27)

Each command and each option of 3.2.0 stays. This version repairs the undo of the write
program, the reading of CSV and text files, and the search for a person.

### Upgrade from 3.2.0

1. Install the new version: `npm i -g ask-marcel-office-cli@latest`. Your sign-in
   stays, and so do the write commands that you turned on.
2. Restart all programs that use Ask Marcel, also your AI app with its MCP servers. An
   old program that still runs refuses to undo a move or a delete that this version made
   (`run_unreadable`).
3. If a script or an agent of yours moves To Do tasks or uses `undo`, know the new error
   codes. Read the whole message before a new try: it says what is there now and
   what to do.
   - `undo_not_finished`, `todo_undo_not_finished` and `todo_move_not_finished`: the work
     is not complete, or it is not sure what an earlier try left. No second copy is made.
     A task can be in both lists for now.
   - `undo_running` and `work_running`: another program does the same work at this moment,
     so this one changed nothing.
   - `work_unreadable`: the note of an earlier try cannot be read, so this one changed
     nothing. The message names the file.
4. If a script of yours reads the table of a CSV file, look at one file with `;` or tabs
   between its cells. It came out as one column before, and is now a table. Two rare
   kinds of file with commas are cut in another way too: the changelog of read names them.

### Added

- The undo of a move or a delete keeps how far it is. When it is stopped, the next one
  ends the work, or changes nothing and names what to look at.
- Two undos of the same run cannot work at the same time.

### Changed

- After a move of a To Do task, when the answer to the delete of the original is lost,
  late or a server error, both tasks stay, and the message names them. Before, the
  command could delete the new one, and Microsoft could still delete the old one.
- `get-user` with a mail address says "not found" only when both of its searches really
  answered. When Microsoft was busy, the error now says that.

### Fixed

- A stopped `move-todo-task`, and a stopped undo of a move or a delete, could make a
  second copy at the next try. This is repaired for a To Do task with its steps and
  files, a file of a draft, a calendar draft, a Planner bucket and a Planner task.
- A CSV file with `;` between the cells, as Excel writes it in many countries, or with
  tabs, came out as one column.
- A text, CSV or HTML file in Windows-1252 or UTF-16 lost its accents, or was refused.
- A large file and the pictures of a long scanned PDF needed very much memory, which
  could end the program on a computer with little free memory.
- With Bun as the runtime, the installer of `install-browser` and the token helper no
  longer read settings files of Bun (`bunfig.toml`, `.env`) in the folder where you start
  the program. When you start the package itself with Bun, Bun still reads them: use Node,
  or start it in a folder of your own. On Node nothing was wrong.

The full list of changes of each program:
[auth 1.2.1](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/auth/CHANGELOG.md),
[read 1.2.1](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/CHANGELOG.md) and
[write 1.3.0](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/CHANGELOG.md).

## 3.2.0 (2026-12-24)

Each command, each option and each exit code of 3.1.0 stays. New are the command
`install-browser`, some fields in the answers, and other words in some errors.

### Upgrade from 3.1.0

1. Install the new version: `npm i -g ask-marcel-office-cli@latest`. Your sign-in
   stays, and so do the write commands that you turned on.
2. Restart all programs that use Ask Marcel, also your AI app with its MCP servers.
   An old program that still runs beside a new one can end your sign-in (see
   "Fixed"). A server that starts with `npx -y -p ask-marcel-office-cli` gets the new
   version at this restart.
3. If you copied the folder `skills/` of this repository: it is gone, and its skill
   gets no more changes. A copy from 3.0.0 or 3.1.0 still works with this version. The
   repository [`ask-marcel`](https://github.com/ask-marcel/ask-marcel) has a new skill
   with the same name, for the same folder, so the two cannot be there together. Before
   you install the new one, open `SKILL.md` in `~/.claude/skills/ask-marcel/`, or in the
   skill folder of your agent. Only if its title starts with "Answer a question", delete
   that folder. With another title it is the new skill: keep it. If you also copied
   `ms365-document-reader.md` into the agents folder of your agent, delete that file.
4. If a script or an agent of yours reads the errors of the write program:
   - Read the field `hint` too (the line `hint:` in a text error). When it says to look
     with a command first, do that before a new try. The words "retry once" are no
     longer in `error` when a command that creates something fails in this way.
   - After an error of `create-reply-draft` or `create-forward-draft`, do not write into
     a draft before you read the whole error. The command now moves its unfinished
     draft to Deleted Items when it can, and the error says so.
5. If a script or an agent of yours calls `find-mail-drafts` with `--to-recipients`, read
   the new field `recipientUnknown` too, before you make a new draft.
6. If a script of yours reads the text output of the read program, know that lines that
   start with `missing:` can now stand after the answer and after its `---` footer. Use
   `--output json` in a script: there it is the field `missing` in `data`.

If you come from 2.8.0, do the steps of
[3.1.0](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/cli/CHANGELOG.md#310-2026-12-23),
but do not copy the folder `skills/` in step 3. A copy from 2.8.0 calls a program that is
gone: delete it as step 3 above tells.

### Changed

- When a command that creates something gets no clear answer from Microsoft, its error
  has a `hint` that names the command to look with first. Before, `error` said to
  retry once, and a new try could make the same thing twice. `copy-drive-item` gives the
  hint for each error after Microsoft accepted the copy: a part of it can be there. Only
  a copy that still runs keeps its own message.
- `create-reply-draft` and `create-forward-draft` with `--body-content-type HTML` make an
  HTML draft from a plain-text mail. Before, they refused it and left an empty draft.
- `--output-dir` gives a number to the second of two images whose names differ only in
  capital letters, or in the way an accent is written: `logo-2.png`. This is the same on
  each system, so on Linux such a file has another name than before.
- Over MCP, the refusal of large images says "too large for one answer" and names
  `outputDir`. Before, it named the flag of the command line.
- In text output, an `error:`, a `note:` and the values in the `---` footer stay on one
  line. Before, a line break in a file name or in a text of a mail could make a line that
  looked like one of the program, for example `hint:`.
- `list-sharepoint-site-members` reads each page of the owners and of the access rights,
  up to 100 pages. Before, it gave only the first page, without a word.
- `convert-team-channel-messages-to-markdown` reads the other replies of a post that has
  more than Microsoft gives with it, up to ten more pages for each post.

### Added

- On a computer with no Edge and no Chrome, for example a Linux server,
  `ask-marcel-office-auth install-browser` downloads a browser for the sign-in into a
  folder that no other program cleans. When no browser is there, the error now names
  this command.
- An answer of the read program names the parts that it does not hold, in the field
  `missing`: what it is, why (`refused`, `limit`, `too-large` and others) and the whole
  error of Microsoft. In text output, each part has a line at the end. This is so for:
  - the pictures of a mail, of a signature, of a Teams post and of a OneNote page, and
    the list of the attachments of a mail
  - the replies and the posts of a Teams channel
  - the SharePoint links in a mail, a group post or a document
  - the files of a zip that did not convert
  - the owners, the members and the access rights of a site
  - the teams, groups, channels and libraries that Microsoft refused to
    `list-accessible-drives`
  - the file counts of `list-accessible-drives` and `search-all-accessible-sites`
  - the values of `my-quick-context`

  When nothing of these is missing, the field is not there. Other commands do not have
  it yet, so no `missing` is not a promise that nothing was cut.
- `find-mail-drafts` has the field `recipientUnknown`: the drafts with the right subject
  that are no match for `--to-recipients`, but that have no recipient, or one with no
  address. Each one can be the draft that you look for.
- The items in `failed` of `apply-todo-ops` can have a `hint`.
- Over MCP, the answer of a saved file has a `warning` when a temporary file could not be
  removed, and an error names each file that the call could not remove.

### Fixed

- After a program was killed during a sign-in, two others could use the same sign-in
  data at once, which could end your sign-in. The error `sign_in_in_progress` now names a
  file that blocks the sign-in. Such a file blocks for 10 minutes at most.
- An error while a reply or a forward is made no longer leaves an empty draft in your
  mailbox without a word. The command takes its own draft back, or the error names it
  and gives the next step.
- `find-mail-drafts` refused the whole list when one draft had an empty field, for
  example no subject, so a draft that was there was not found.
- Two images whose names differ only in capital letters no longer replace each other on
  macOS and Windows.
- A Word or PowerPoint file with a password now gives an error that says so. Before, it
  looked like a damaged file, and an old `.doc` gave noise as its text.
  `extract-sharepoint-links-in-documents` says it too, for Excel also.
- The error of a reply or a forward that is not finished said to read the draft with
  `get-mail-message --id`, an option that does not exist. It now says `--message-id`, and
  so do the help texts. A check now compares each option that a text of the programs
  names with the real options.
- An error inside an answer, for example of one link, named the programs `{auth-bin}` and
  `{bin}`. It now gives their real names.
- Over MCP, a program that is killed while it saves a file leaves no empty file under the
  name that you gave. A disk with no hard links (for example FAT) can still have one.

The full list of changes of each program:
[auth 1.2.0](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/auth/CHANGELOG.md),
[read 1.2.0](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/read/CHANGELOG.md) and
[write 1.2.0](https://github.com/ask-marcel/ask-marcel-office-cli/blob/main/write/CHANGELOG.md).

## 3.1.0 (2026-12-23)

This is the first version on npm after 2.8.0, so this section gives all the changes
since 2.8.0. 3.0.0 has a tag in the repository, but it was not published.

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

   If you copied the `skills/` folder of the repository, copy it again from
   [this version](https://github.com/ask-marcel/ask-marcel-office-cli/tree/v3.1.0/skills).
   The old copy calls `ask-marcel-office`, which is gone.

4. Turn on the mail drafts if you use them. Each command that changes
   Microsoft 365 is now off after the install:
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
- `help-json` gives `effect` for each command, not `mutates`. To find the commands
  that write, test that `effect` is not `read`. A script that tests
  `mutates === true` finds no write any more. An entry with no `effect` is a helper
  of the program, such as `docs`, `help-json` or `mcp`. Helpers do not change
  Microsoft 365, with one exception: `undo --apply` of the write program. Treat
  `undo` as a write. With `--terse`, no entry has an `effect`: leave it out for this
  test.
- The MCP servers take only the arguments that a tool has. A wrong one, for example
  `output-path` in place of `outputPath`, is refused before anything runs, and the error
  gives the right spelling. Before, it was dropped in silence. An MCP client that
  adds arguments of its own to each call (reported for n8n) is refused too.
- Over MCP, `dryRun`, `outputPath` and `outputDir` go beside `params`. Inside it,
  they are refused.
- Over MCP, `outputPath` and `outputDir` write only new files and never replace one.
  On the command line, `--output-path` still replaces the file.
- Over MCP, a text above 1 MB is refused, and the error says to use `outputPath`. A
  JSON answer above 8 MB is refused too, and the error names `select` and `top`
  when the command has them.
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
- `ask-marcel-office-auth login --keep-alive` renews your sign-in before it ends,
  for a program or a scheduled job. With less than 2 hours left, a browser window
  opens and closes by itself. It asks for no password: when Microsoft wants one,
  the command fails with `sign_in_needs_person`, and you run
  `ask-marcel-office-auth login --renew`.
- `ask-marcel-office-write update-mail-draft --comment-file` takes the text of a
  reply from a file.

### Fixed

- A write that gives no file (for example `create-mail-draft`) with `--output-path` or
  `--output-dir` made its change and then answered an error, so a second try made
  it again. It is now refused before anything runs, on the command line and over
  MCP.
- An option of a command that has none (for example `get-mailbox-settings`) is
  refused over MCP. Before, it was ignored.
- Over MCP, the help and the errors name the arguments of the tools, such as
  `outputPath`, and not the flags of the command line.
- `npm i -g` works with npm 12, which refuses the way 2.8.0 gets its spreadsheet
  library.
- A rare odd answer of Microsoft, for example one with no usable access token, no
  longer ends your sign-in session early. The new refresh token in it is now kept.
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

## 3.0.0 (2026-12-22)

This version has a tag, and it was not published on npm. All its changes are in the
section 3.1.0.
