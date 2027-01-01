# Changelog

All notable changes to `@ask-marcel/office-read` are documented here. The history
before the package split is in the root `CHANGELOG.md` (`ask-marcel-office-cli`
2.8.0 and before).

## Unreleased

### Added: download-meeting-transcript

- `download-meeting-transcript --url <recording link>` gives the transcript of
  a Teams meeting as markdown, with the name and the time: a new
  paragraph each time the speaker changes, and about each minute when one speaker
  talks on. People who share one microphone in a room can all have one name. `--drive-id` with `--item-id` name the recording
  too. `--format vtt` and `--format json` give the content as SharePoint sends
  it, and `--output-path` saves it.
- `--url` takes the `.mp4` link of a chat, a sharing link, the address of the
  Stream page, or a Teams recap link that names the file.
- When the recording has more than one transcript, the command takes the
  earliest one, and the `note` lists the languages. `--language` takes another.
- It needs the recording: a meeting with a transcript and no recording has no
  file to read. A recording of another organization is not supported.
- A transcript whose text holds a SharePoint download link with a secret in it
  is refused in every format.
- Before the first use, you confirm one time that your company allows apps to
  read meeting transcripts: `--company-allows-apps yes`. It is off by default in
  Microsoft 365, and a program cannot see the setting. An AI agent asks you
  first and does not confirm it by itself. The answer counts for the account
  that is signed in, in `~/.ask-marcel/transcript-access.json`; `no` takes it
  back. Without it, the command stops and says what to ask the IT of your company.
- Each time, before it asks for the transcript, the command checks that you can
  open and edit the recording, and that the normal download of the video gives
  its first byte. When one of them is a no, fails or is not clear, it stops
  (`transcript_download_not_allowed`) and says to ask the organizer. A person
  with only "Can view" is always stopped. After a refusal, it tries no other
  address and no other format.
- It is experimental: Microsoft does not document the SharePoint route.
- It needs a sign-in program that knows the `sharepoint` tier. An older one
  gives an error that says to update it.
- In the library, the client of `createReadClient` has `getSharePoint`, and the
  type `SharePointTokenSource` is exported.
- In the library, `fetchUrl` of the read graph takes `firstByteOnly`.
- Read package now: 206 commands, 209 entries in `help-json`.

### Fixed: a refusal with the body `null` keeps its status

An error answer of Microsoft whose body is the JSON `null` was reported as a
network error. It now gives its HTTP status.

## 1.2.2

### Fixed: a mail with tables inside tables did not end

- The work doubled with each level of tables inside tables. An automatic mail of 2 to 3 MB
  was not ready after two minutes. Invented mails like it now take less than a second, and
  the text of ordinary mails is the same.
- A page or a mail with tens of thousands of paragraphs, pictures or rows side by side is
  also faster, and needs less memory.

### Added: the answer says when a text is simplified

- An HTML text that is still too large or too deeply nested comes as plain text, with a
  note above it. The answer then has `simplified: true`. This is in
  `convert-mail-to-markdown`, and for an HTML page or a saved mail in the commands that
  convert a file. It is also there when the conversion failed and gave plain text.

## 1.2.1

### Fixed: get-user said "not found" when only its second search failed

- `get-user` with a mail address asks by the sign-in name and then by the mail address.
  When the second request failed, for example because Microsoft was busy, the answer was
  the 404 of the first. It is now the error of the second one. A 404 comes only when both
  requests answered. A search answer that cannot be read has the new error code
  `user_search_unreadable`, and not a 404.

### Fixed: a CSV file with semicolons came out as one column

- Excel writes `;` between the cells in the countries where the comma is the decimal
  sign. Such a file, and one with tabs, is now a table with its real columns. A first line
  `sep=;` is obeyed and left out of the table.
- The comma stays the separator when the rows do not prove another one, so a file with
  commas and a `;` in its texts does not change. Two kinds of file without a row of names
  are the exceptions, because nothing in them shows the difference. A list of one column
  with a `;` in each row is now read as a table with two columns. And a comma file where
  each comma stands between two digits, with a `;` or a tab in each row (`1;2,50`), is now
  cut at the `;` or the tab: the comma counts as a decimal sign.
- A file that has more than 50 000 cells only with this separator keeps the form it had.

### Fixed: a text in another character set lost its accents, or was not read

- A text file in Windows-1252 or UTF-16 (Excel and Notepad on Windows write them) is now
  read right, also inside a zip, in a saved mail (`.msg`, `.eml`) and in an attached mail.
  An HTML or XML file can name its own character set.
- This is for the names that end in `.csv`, `.htm`, `.html`, `.ics`, `.json`, `.log`,
  `.md`, `.sarif`, `.txt`, `.xml`, `.yaml` or `.yml`. Another text file in such a character
  set, for example `.sql`, `.tsv` or `.ini`, is refused with `unsupported_format` as before.

### Fixed: large files and the pictures of a long scanned PDF needed very much memory

- The commands that give the images of a PDF kept the pixels of every page in memory to
  the end. They now keep those of one page at a time. The images are the same.
- A large CSV and each other large file needed up to about 40 times its size in memory.
  They now need much less. The results are the same.

### Fixed: the token helper reads no settings files of your folder

- After a sign-in with Bun, this program starts the token helper with Bun. It now starts
  in its own folder, so `bunfig.toml` and `.env` in your folder do not count for it.
- When you start this program itself with Bun, Bun still reads these files, before our
  program runs. Use Node, or start it in a folder of your own.

## 1.2.0

### Added: an answer names the parts that it does not hold

- The field `missing` is a list of `{ part, reason, name?, count?, read?, error? }`. `part`
  is what is not there, `reason` is why (`refused`, `limit`, `too-large`, `not-a-picture`,
  `not-found`, `not-converted` or `unreadable`), and `error` is the whole error of
  Microsoft. When nothing is missing, the field is not there, and the answer is as before.
- These commands have it: `convert-mail-to-markdown`, `convert-group-post-to-markdown`,
  `get-mail-signature`, `convert-team-channel-message-to-markdown`,
  `convert-team-channel-messages-to-markdown`, `get-onenote-page-as-markdown`,
  `extract-sharepoint-links-in-mail`, `extract-sharepoint-links-in-group-post`,
  `extract-sharepoint-links-in-documents`, `list-sharepoint-site-members`,
  `list-accessible-drives`, `search-all-accessible-sites`, `my-quick-context`, and each
  command that converts the files of a zip.
- `list-accessible-drives` names each team, group, channel or library that Microsoft
  refused (400, 403 or 423), with the path (`source`), the status and how it was found
  (`foundBy`). Before, it was left out without a word. A refused team or group can be
  named although its library came another way.
- In text output, each missing part has a line that starts with `missing:`, after the
  answer and after its footer.

### Changed: more pages are read

- `list-sharepoint-site-members` gave only the first page of the owners and of the access
  rights. It now reads each page, up to 100.
- `convert-team-channel-messages-to-markdown` gave only the replies that Microsoft sends
  with a post. It now reads the others too, up to ten more pages for each post.

### Changed: a text from outside stays on its line

- In text output, an `error:`, a `note:` and the values in the `---` footer stay on one
  line, also when a file name or a text of a mail has a line break.

### Added: find-mail-drafts names a draft whose recipient is not known

- With `--to-recipients`, a draft with the right subject and no recipient, or one with
  no address, was left out without a word, so a caller could make a second draft. It is
  now in the new field `recipientUnknown`, and never in `matches`. Look at it, or ask,
  before you make a new draft. Without `--to-recipients` the field is empty.

### Fixed: one draft with an empty field stopped find-mail-drafts

- Microsoft can give a draft with no subject, no address or no list of recipients. One
  such draft made the command refuse the whole list, so a draft that was there was not
  found. A field of a draft in the answer can now be `null`.

### Fixed: images with nearly the same name, and files that stay

- `--output-dir` gives a number to the second of two images whose names differ only in
  capital letters, or in the way an accent is written. On macOS and Windows the second
  one replaced the first.
- Over MCP, a file gets its name only when its content is there, so a program that is
  killed leaves no empty file under it (a disk with no hard links still can). An answer
  names each file that the call could not remove.
- Over MCP, the refusal of large images names `outputDir`, not the flag of the command
  line.

### Fixed: a file with a password looked like a damaged one

- A Word or PowerPoint file with a password gives an `api_error` with the status 415 that
  says so. An old `.doc` gave noise as its text. `extract-sharepoint-links-in-documents`
  said that such a file is no Office document, also for Excel.

### Fixed: an error inside an answer named `{auth-bin}` and `{bin}`

- The errors in `links` and `missing` now give the real names of the programs.

## 1.1.0

### Changed: the MCP tools refuse an unknown argument

- An argument that a tool does not have (for example `top` beside `params`) was
  dropped, and the command ran without it. It is now refused before the command
  runs, and the error says where an option goes.
- `tools/list` shows `additionalProperties: false` for each tool.

### Changed: `outputPath` over MCP never replaces a file

- Over MCP, `outputPath` wrote over a file that was there. Now it writes only a
  new file: a path that exists (a file, a folder or a link) is refused with
  `file_exists`, and nothing is written. The command line does not change:
  `--output-path` replaces the file, as before.
- `outputDir` over MCP also writes new files only. When one image has the name of
  a file that is there, no image is written.

### Changed: a text above 1 MB is refused over MCP

- One MCP answer could hold a converted file of any size. A text above 1 MB is
  now refused with `text_too_large`, and the error says to use `outputPath`. It is
  the limit that the base64 answers have.
- A JSON answer above 8 MB is refused with `answer_too_large`, because a client
  closes the connection on a larger message. The error names `select` and `top`
  when the command has them.

### Fixed: a param of a command that has none

- `get-mailbox-settings` ignored a param (for example `select`, over MCP or in the
  library) and gave the full answer. It is now refused with `unknown_parameter`,
  and so is a param of each other command that has no option.
- `docs constructor` and the same call of `get-command-docs` crashed. They now
  answer that the command is unknown.

### Fixed: the docs over MCP named the flags of the command line

- The pages of `get-command-docs`, the notes and the errors now name `outputPath`
  and `outputDir`. The command line keeps its text.

## 1.0.0

### Changed: the help of list-planner-tasks names list-plan-tasks

`list-planner-tasks` gives the tasks of the signed-in user, so a task with no
assignee can be absent. The help now says that, and names
`list-plan-tasks --planner-plan-id <id>`, which gives each task of one plan.

### Security: fast-xml-parser past two advisories

`fast-xml-parser` goes from 5.8.0 to 5.12.1 (GHSA-7cfw-w2rf-f3jc, moderate:
quadratic time in the attribute scan of the validator; GHSA-474x-hrwr-fgx4,
low: quadratic time on unterminated tags inside stop nodes). Read does not
reach either path today: it parses the XML of Office files without
validation and without stop nodes.

### Security: mammoth past a high advisory

`mammoth` goes from 1.12.0 to 1.12.3 (GHSA-fp33-4hh4-xjj5, high: a regular
expression in the style-map tokeniser backtracks without limit on an
unterminated quoted string with many backslash escapes, and blocks the event
loop). Read reaches it: a `.docx` file can embed a style map, and read
converts `.docx` files with mammoth.

### Added: --mark-quoted on convert-mail-to-markdown and convert-group-post-to-markdown

- With `--keep-quoted true`, `--mark-quoted true` writes one fixed line,
  alone on its line, where the quoted reply chain or forwarded-message block
  starts: `<!-- ask-marcel:quoted-part -->`. A caller can split the full body
  at the line into the own text and the quoted part.
- The text before the line is the same bytes as the text before the strip
  marker line of the default form. This is also true when the cut is inside a
  blockquote or a list item. The command converts the quoted part on its
  own, so the quoted part loses the outer blockquote level or list indent,
  but no text.
- The cut uses the same markers as the default strip, for HTML and plain-text
  bodies. A body with no quoted part has no line. The answer has no quote
  `note`, the same as with `--keep-quoted true` alone.
- The command refuses `--mark-quoted true` without `--keep-quoted true`
  with a `validation_error`.
- The other commands that take `--keep-quoted` (`.msg`, `.eml`, attachments,
  zip files, drive items) do not have the option.

### Added: list-todo-task-attachments

- `list-todo-task-attachments --todo-task-list-id --todo-task-id` lists the
  file attachments of a To Do task: the `id`, `name`, `size`, `contentType` and
  `lastModifiedDateTime` of each one
  (`GET /me/todo/lists/{id}/tasks/{id}/attachments`).
- It is the source of the id that `remove-todo-task-attachment
  --attachment-id` of the write bin takes. `get-todo-task` and
  `list-todo-tasks` give only `hasAttachments`: Graph accepts
  `--expand attachments` on a task and returns no `attachments` field.
- The answer never has `contentBytes`: the command drops the field if Graph
  returns it.
- The command has no OData option (`--select`, `--top` and the others).
- Read package now: 205 commands, 208 entries in `help-json`.

### Fixed: the hint of a refused sharing link

The `accessDenied` hint names the causes of a refused OneDrive or SharePoint
sharing link (`resolve-drive-share-link`): the link is only for specified
persons, the owner removed it, or it expired. The hint tells you to open the
link in a browser with the same account. If the browser shows "You need
access", get access from the owner. The error code stays `accessDenied`.

### Changed: the hint of a sign-in session that ended

When the token helper of `@ask-marcel/office-auth` says that the sign-in session
ended (Microsoft limits it to about 24 hours after the browser sign-in, and a
sign-in policy of the organization can make it shorter), the
error names `cause session_ended`, and the hint tells you to run a plain
`ask-marcel-office-auth login`, with `--renew` if it opens no browser. The error codes stay `not_authenticated` and
`secondary_token_unavailable`.

### Fixed: a workbook that declares a range much larger than its data

A workbook (`.xlsx`, `.xlsm`, `.xls`) can declare a used range that is much
larger than its data, for example the full grid `A1:XFD1048576` after a format
on full columns. The markdown conversion walked each cell of that range: one
workbook of 1.6 MB took 1,603 seconds.

- The conversion now reads only the cells that have data. Its time is in
  proportion to the size of the file, not to the declared range. A test
  workbook with two rows of data and the range `A1:XFD1048576` converts in
  5 ms.
- The `--max-cells` cap now applies before the CSV step. A sheet with more
  cells (rows with data × columns) than the cap gets its hint immediately, and
  no conversion of that sheet starts.
- One change in the output: a table has no empty columns to the right of the
  last column with data. Before, a sheet got one empty column for each column
  of its declared range. The rows, the empty columns between data and the hint
  text do not change.
- This applies to each command that converts a workbook: a drive item, a mail,
  calendar or group post attachment, a zip entry, a local file and the diffs.

### Added: the library option `interactive`

`createEnvThenHelperTokenSource` and `createReadClient` take
`{ interactive?: boolean }`, and the library exports the type
`TokenSourceOptions`. With `interactive: false`, the token helper gets no
terminal: it opens no browser, it waits for no person, and it stops after
90 seconds at most. A token that it cannot renew alone is the error
`not_authenticated` or `secondary_token_unavailable`. When the program does not
give the option, the value is `process.stdin.isTTY === true`, as before.

### Fixed: the library texts name the bins

A command that a program runs through the library returned texts with a bin
placeholder (`{auth-bin}`, `{read-bin}`, `{write-bin}`, `{bin}`), because only
the CLI and the MCP server filled them. The registry of the library (`commands`) now
fills them with the bin names of the packages: the `message` of each error, the
texts of `meta`, and the `note` of an answer. The other fields of an answer are
data from Microsoft 365 and do not change.

### Added: the local commands in the library

`executeLocal` of `convert-local-file-to-markdown` and
`extract-local-file-images` asked for a full file system, with the functions
that write and delete, and the library exported none.

- `executeLocal` now takes a `ReadOnlyFileSystem`: an object with `readBytes`
  only. The two commands used no other function.
- The library exports `createLocalFileReader()`, which reads with the file API
  of the runtime (Bun or Node), and the type `ReadOnlyFileSystem`.
- `execute` of these two commands returns an error that names
  `executeLocal(createLocalFileReader(), params)`.

### Changed since ask-marcel-office-cli 2.8.0

If you used `ask-marcel-office-cli` 2.8.0, these changes apply to you:

- The bin is `ask-marcel-office-read`, not `ask-marcel-office`.
- The sign-in is in `@ask-marcel/office-auth`: `ask-marcel-office-auth login`,
  `logout` and `status`. `scopes-check` is gone: use
  `ask-marcel-office-auth status`.
- `update` is gone. Update with `npm i -g ask-marcel-office-cli@latest`.
- The mail drafts and the three PDF conversions are in
  `@ask-marcel/office-write`. The read bin and the read MCP server name that
  package when you ask for one of them.
- The MCP server has three tools: `list-commands`, `get-command-docs` and
  `run-command`.
- `help-json` and `commands.json` give `effect` for each command, not
  `mutates`. Code that tests `mutates === true` finds nothing now.
- A text error has a `code:` line under the `error:` line.
- When Graph refuses a basic or a guest token with a 401
  (`InvalidAuthenticationToken` or `TokenExpired`), the bin sends the request
  one more time with a newer token.
- A read command can send a POST only to `/search/query` and
  `/me/calendar/getSchedule`. Another POST fails with `write_refused` and is not
  sent.
- PDF text extraction works again on Node 20 (`unpdf` is below 1.8.0).
- The library is new: `commands`, `createReadGraph`,
  `createEnvThenHelperTokenSource`, `createReadClient` and four types. It has
  no `buildDeps`, `createGraphClient` or ports of 2.8.0.

### Fixed: the read defects of the QA of 2026-11-26

- The image commands (`extract-drive-item-images`,
  `extract-mail-attachment-images`, `extract-group-post-attachment-images`,
  `extract-teams-chat-message-images`, `extract-local-file-images`) printed any
  size of base64 on stdout in the JSON modes: one attachment gave 6 MB. An
  answer whose images total more than 1 MB of base64 is now refused with
  `inline_too_large` when you give no `--output-dir`. The message gives the
  total size and the number of images, and it names `--output-dir`. The text
  mode and the MCP server refuse the same answer: before, they printed one line
  with the number of images. A smaller answer is not changed.
- `search-all-files` had no limit below its 25 pages of 200 files: a common
  word gave 4,880 files and 6 MB in 37 seconds. It has a new option `--top` (a
  whole number from 1 to 5000, default 100) and stops paging when it has that
  many files. When the index has more files than the answer, the answer has
  `truncated: true` and a `note` that tells you to give a larger `--top` or a
  narrower `--query`. The fields of each file are not changed. If you need
  more than 100 files, give `--top`.
- `--top` had no effect on `list-planner-tasks`,
  `list-incomplete-planner-tasks` and `list-mail-attachments`, because Graph
  ignores `$top` on these paths (`--top 1` gave 21, 21 and 3 items). With
  `--top N`, the bin now keeps the first N items when Graph returns more, and
  adds a `note` that says that the cut is client-side and gives the number of
  items that Graph returned. With no `--top`, the answer is not changed.

### Fixed: JSON files, Outlook links and the text of a network error

- `download-drive-item-content` failed on a `.json` file with "unexpected
  envelope" and a status of 500. The client parsed the bytes of a file with the
  content type `application/json` as a Graph answer. The content of a file is
  now never parsed: each command that reads a file gets its bytes (the
  downloads, the conversions, the zip and the diff commands). A download
  address comes only from the redirect of Graph, never from the content of a
  file.
- `resolve-mail-link` and `resolve-calendar-link` gave an id that
  `get-mail-message` and `get-calendar-event` refused when the id had `-` or
  `_`. Outlook on the web writes these two characters as `/` and `+` in its
  address. The two commands now give the id in the form that Graph takes, for
  each link shape. A `+` with no percent code in an OWA query is read as a `+`
  of the id.
- `outlook.cloud.microsoft`, the host that Outlook on the web now opens on, is
  an accepted host of `resolve-mail-link` and `resolve-calendar-link`. Before,
  the two commands refused it. `resolve-drive-share-link` and
  `resolve-teams-link` point at the correct command for a link on that host.
- The text of a network error names the method, the host and the path of the
  request, and never the query. Before, a failed download gave the full URL
  with its temporary access value (`tempauth`), and a failed listing gave the
  cursor and the search words of the request.

### Fixed: zip images and the MCP parameter keys (QA of 2026-11-16)

- `convert-local-file-to-markdown --include-images true` on a `.zip` printed
  all the images of the entries as base64 on stdout. More than 1 MB of inline
  images is now refused with `inline_too_large`, and the message names
  `--output-dir`.
- `--output-dir` on that result writes each image as
  `<dir>/<entry path>_<image path>` and puts `savedTo` in the place of
  `base64`. Before, it failed with `no_media`.
- `--output-path` on the result of a zip conversion writes one markdown file,
  with a `# File: <entry path>` heading for each entry. Before, it failed with
  `no_inlined_bytes`. `--output-dir` and `--output-path` work in one call.
- `--output-dir` replaces `\` in an image path, as it replaces `/`. A path from
  a hostile document or zip cannot put a file outside the directory on Windows.
- The MCP `params` take the flag name that the docs show (`message-id`, with or
  without `--`) and the camelCase key (`messageId`). Before, only the camelCase
  key ran, and the error named the key that it refused. One parameter in two
  spellings fails with `duplicate_parameter`.
- The MCP `params` take a number or a boolean as a value. Before, a number
  failed with MCP error -32602.

### Added: the read commands, the bin, the MCP server and the library

The read commands moved here from `ask-marcel-office-cli` 2.8.0 (phase 6 of the
package split), with the read bin and the read package in place of the old
names. Their Graph calls are the same as in 2.8.0. The list above gives the
answers that changed.

- The 204 read commands: every command of 2.8.0 that changes nothing in the
  tenant, with the conversion of Office files, PDF and mail to markdown. Each
  command runs on the read graph alone.
- The bin `ask-marcel-office-read` with the 204 commands, `docs`, `help-json`
  and `mcp`. `help-json` lists these 207 entries. A write command answers with
  the write package and its command line, and `login` with the auth package.
- The sign-in: the `ASKMARCEL_TOKEN_<TIER>` variables, else the token helper of
  `@ask-marcel/office-auth`. The bin keeps no token cache and writes no locator
  file.
- `mcp`, the MCP server `ask-marcel-office-read` with three tools:
  `list-commands`, `get-command-docs` and `run-command`. A write command gets a
  pointer to `ask-marcel-office-write mcp`.
- The library exports `commands`, `createReadGraph`,
  `createEnvThenHelperTokenSource`, `createReadClient` and the types `Command`,
  `ReadGraph`, `TokenSource` and `Result`. It has no `buildDeps`, no ports and
  no adapters of 2.8.0. `dist/index.js` loads no logger, commander, MCP SDK or
  update notifier.
- `./commands.json`: the command manifest of the 204 commands.
- Runtime dependencies: the 12 converter, logger and update-notifier packages
  of 2.8.0, and `zod`. The bundle keeps them external, and it inlines
  commander, the MCP SDK and `diff`.

### Added: the package skeleton

The workspace folder, its checks and its build. The bin answers `--version`;
the library exports the `Result` type. No command yet.
