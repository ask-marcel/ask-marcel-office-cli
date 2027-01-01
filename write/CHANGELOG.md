# Changelog

All notable changes to `@ask-marcel/office-write` are documented here. The history
before the package split is in the root `CHANGELOG.md` (`ask-marcel-office-cli`
2.8.0 and before).

## 1.3.2

### Fixed: a refusal with the body `null` keeps its status

An error answer of Microsoft whose body is the JSON `null` was reported as a
network error. It now gives its HTTP status.

## 1.3.1

### Fixed: a new text in a reply draft removed the line above the quoted mail

- `update-mail-draft --comment` and `--comment-file` now keep the line that Outlook draws
  between your text and the quoted mail. They add no second line, also after more changes.
- An own line (`<hr>`) in your text stays while it is in your text, as before.
- A draft that lost its line with an older version does not get it back.

## 1.3.0

### Fixed: the undo of a moved To Do task could make a second copy

- An undo that was stopped between its copy and its delete left two tasks, and the
  next undo made a third. The undo now keeps in the run journal how far it is. The next
  one ends the work, or changes nothing and names the two tasks to look at.
- The command `move-todo-task` (and a move in `apply-todo-ops`) that was stopped between its
  copy and its delete left the task in both lists, and the same command made one more copy.
  The next one now ends the work, or changes nothing and names the two tasks to look at.
- The undo of a deleted task had the same fault, and has the same repair.
- So had each other undo that makes a deleted thing again: a step or a file of a To Do
  task, a file of a mail draft or a calendar draft, a calendar draft, a Planner bucket and a
  Planner task. When it is not sure that the thing is there again, the undo changes nothing
  and names it (`undo_not_finished`).
- A move, and its undo, no longer lose the task when the answer to the delete of the
  original is lost, late or a server error: both tasks stay, and the message names them.
- Two undos of the same run cannot work at the same time: the second one says so
  (`undo_running`) and changes nothing. The lock of a killed undo holds nobody back.
- After an undo of 1.2.0 that was stopped, this version makes no second copy: it names the
  two tasks. Version 1.2.0 refuses the undo of a move or of a delete that this version made
  (`run_unreadable`).

### Fixed: the token helper reads no settings files of your folder

- After a sign-in with Bun, this program starts the token helper with Bun. It now starts
  in its own folder, so `bunfig.toml` and `.env` in your folder do not count for it.
- When you start this program itself with Bun, Bun still reads these files, before our
  program runs. Use Node, or start it in a folder of your own.

## 1.2.0

### Fixed: a reply or a forward left an empty draft after an error

- An HTML comment on a plain-text mail was refused after the draft was made. The
  draft is now HTML, with the comment above the quoted text.
- When the second request to Microsoft fails, `create-reply-draft` and
  `create-forward-draft` move their own new draft to Deleted Items, also when
  `delete-mail-draft` is off. They do this only when nothing changed the draft. If
  not, the error names the draft, says what is known of it, and gives the next step.
- That step, and four help texts, named `get-mail-message --id`, an option that does not
  exist. They now name `--message-id`.
- The reason of an undo that failed gives the real names of the programs, not
  `{auth-bin}` and `{bin}`.

### Fixed: a lost answer told an agent to try again, and it made a second item

- When the answer to a request that creates something is lost, the item can
  be there. The error said "retry once". It now names the read command to look with
  first, for example `find-mail-drafts`. The same is true for each
  server error (5xx) whose outcome is not known, also an empty 502. The advice is in
  the field `hint`, and `error` keeps the words of Microsoft.
- `copy-drive-item` gives this `hint` for each error after Microsoft accepted the
  copy, also when the copy itself failed: a part of a large folder can be there.
- `apply-todo-ops` gives the `hint` with each such item in `failed`.

### Fixed: over MCP, a killed program left an empty PDF file

- `convert-mail-attachment-to-pdf` and the two other conversions give the file its name
  only when its content is there (a disk with no hard links can still have an empty
  file). An answer names each file that the call could not remove.

## 1.1.0

### Fixed: a misspelled dry-run on the MCP server made the real write

- The server dropped an argument that a tool does not have. So `dry-run` or
  `dry_run` beside `params`, in the place of `dryRun`, started the real write of a
  command that is on. Each tool now refuses an unknown argument before it runs,
  names it, and gives the right spelling.
- `tools/list` shows `additionalProperties: false` for each tool.

### Changed: `outputPath` over MCP never replaces a file

- `convert-mail-attachment-to-pdf` over MCP writes only a new file. A path that
  exists is refused with `file_exists`. The command line does not change.

### Fixed: the help of `config` names the group `drive`

- The help of `config` and of its MCP tool had five of the six groups.
- `docs constructor` crashed. It now answers that the command is unknown.

### Fixed: the docs over MCP named the flags of the command line

- `get-command-docs` said "`--dry-run` shows each change". Over MCP it is
  `dryRun: true`, beside `params`. The page, its example and the errors now say
  so, and the undo is the tool `undo-apply`. The command line keeps its text.
- `dryRun`, `outputPath` or `outputDir` inside `params` is refused before the
  command runs, and the error says to give it beside `params`.

### Fixed: `--output-path` on a write that gives no file made the change first

- `create-mail-draft --output-path a.md` made the draft, then answered
  `no_inlined_bytes` with no `runId`. A second try made a second draft. Now
  nothing runs, and the error says so. It is the same for `--output-dir`
  (`no_media`), and over MCP. The PDF conversions still write their file.

## 1.0.0

### Added: the reply text of a draft from a file

- `update-mail-draft --comment-file <path>`: the text above the quote comes from
  a local UTF-8 file of at most 1,000,000 bytes, in place of `--comment`. The
  quote stays as it is. `--body-file` on this command replaces the whole body.
  The file goes with none of `--comment`, `--body-content` and `--body-file`.

### Added: rename, move and copy of OneDrive items

- `rename-drive-item --item-id --name [--drive-id]` gives a file or a folder a
  new name in its folder.
- `move-drive-item --item-id --to-folder-id [--drive-id]` moves it to another
  folder of the same drive.
- `copy-drive-item --item-id --to-folder-id [--to-drive-id] [--name]
  [--drive-id]` copies it, also to another drive. The run waits up to 60 s for
  the end of the copy, and gives `long_action_still_running` after that.
- A name that the target folder has already is refused with
  `drive_name_exists`, and the root folder with `drive_item_is_root`.
- The undo renames or moves the item back, or moves the copy to the recycle
  bin, only if the item did not change after the run. The three commands are in
  the switch group `drive`.
- The write graph has the new member `postAndWait`: a POST of a long action of
  Graph, and the poll of its monitor URL with no token.

### Added: OneDrive files

- `upload-drive-file --file [--drive-id] [--folder-id] [--name] [--replace true]`
  puts a local file of at most 150000000 bytes in a folder of OneDrive or of a
  drive that you can write. A name that the folder has already is refused with
  `drive_file_exists`, unless `--replace true`.
- `create-drive-folder --name [--drive-id] [--parent-id]` makes a folder. A name
  that the parent has already is refused with `drive_name_exists`.
- The undo moves a new file or folder to the recycle bin, or restores the
  previous version of a replaced file, only if the item did not change after
  the run. The two commands have the new effect `drive-write` and are in the
  new switch group `drive` (off by default).

### Changed: the people of a Planner task are checked before the write

- `create-planner-task` and `update-planner-task` read the plan before they
  assign a person other than you, in the dry-run and in the run. On a group
  plan, the person must be a member of the group. On a personal plan, the plan
  must be shared with the person (`sharedWith` of the plan details).
- A person who fails the check is refused before any write, with the code
  `planner_assignee_not_in_plan` and exit code 1. Before this change, the
  dry-run passed and the write failed (a live run of 2026-12-04).
- The dry-run shows the kind of the plan (`planKind`) and the result of the
  check (`assigneeCheck`). When no read can prove the right of a person, it
  says `the assignee was not checked: <reason>`.
- The two commands also declare the scope `GroupMember.Read.All`.

### Added: files on calendar drafts

- `add-calendar-draft-attachment --event-id --file` attaches a local file to a
  calendar draft that this CLI made, up to 150 MB. A file under 3 MB goes in
  one request, a larger file through an upload session. A file on a series
  master is on each date of the series. The dry-run warns of a name that the
  event has already, and of files above 25 MB. Its undo removes the file.
- `remove-calendar-draft-attachment --event-id --attachment-id` removes one
  file. The run journal keeps its bytes, so the undo attaches it again (new
  id). It refuses an attached item, a link, a picture in the body and a file
  above 25000000 bytes before any write. Over MCP it runs on
  `run-destructive-command`.
- Both commands use the guard of the calendar drafts, and are in the switch
  group `calendar`, off by default.
- `delete-calendar-draft` still deletes an event with files, but the undo
  makes the event again without them. The dry-run of such an event shows a
  `warning`, and the undo text of the command says it.

### Added: recurring calendar drafts

- `create-calendar-draft` and `update-calendar-draft` get `--repeat
  daily|weekly|monthly|yearly|none`, `--interval <1-99>`, `--days <list>`
  (weekly only), `--until <YYYY-MM-DD>` and `--count <1-999>`. A monthly
  series repeats on the day of the start, and a yearly series on the day and
  the month of the start. The series starts on the day of the start, in the
  time zone of the mailbox. Each bad combination of the flags is refused
  before any write.
- `update-calendar-draft` and `delete-calendar-draft` accept a series master
  and change or delete the whole series. They still refuse one date of a
  series (`calendar_series`), and the refusal gives the id of the series.
- `update-calendar-draft` changes only the recurrence flags that you give. A
  new `--start` moves the first day of the series. `--repeat none` makes a
  series a single event. It refuses a series of a pattern that this CLI does
  not make (`calendar_series_pattern_unknown`).
- The undo of a create deletes the series, the undo of an update writes the
  recurrence of before back, and the undo of a delete makes the series again
  with the same pattern and range. The changes of single dates and the old
  Teams link are lost, and the result of the undo says so in `now.lost`.

### Added: write commands are off by default

- Each command that changes Microsoft 365 is off until you turn it on. The 3
  PDF conversions are always on. The decision is ADR 0006
  (`docs/adr/0006-write-commands-off-by-default.md`).
- A command that is off answers `write_command_off`, exit code 1, before the
  token step and before any call to Microsoft 365. The refusal tells an agent
  to ask the user first.
- `--dry-run` of a command that is off runs, and its answer has
  `commandOff: true` and a `note`. `undo` is never refused.
- The choice is in `~/.ask-marcel/write-commands.json`. The variable
  `ASKMARCEL_WRITE_COMMANDS` (command names, the groups `mail-drafts`,
  `mail-state`, `todo`, `planner` and `calendar`, or `all`) turns commands on
  for one process. A bad value is the error `write_commands_value_invalid`.
- `config` shows and changes the switches: `--list`, `--enable <names>`,
  `--disable <names>` and `--reset` ask no question, and each change prints the
  new state. With no option on a terminal, `config` shows a numbered list that
  you change and save. With no terminal it prints the list and never waits.
- Over MCP, `run-write-command` and `run-destructive-command` obey the same
  switches, and `dryRun: true` passes. The new tool `config` (actions `list`,
  `enable`, `disable`) is for an agent that the user asks in the chat. Each
  answer of `list-commands` ends with the count of the commands that are on.
- Write package now: 52 entries in `help-json` and 7 MCP tools.
- Library: `commands` is behind the same gate. `execute` of a command that is
  off returns `write_command_off`. `plan` passes, as `--dry-run` does, and the
  `apply` of the plan is behind the gate. The new export
  `createWriteCommands({ enable })` is for a program that chooses in code.
### Added: the library option `interactive`

`createEnvThenHelperTokenSource` and `createWriteClient` take
`{ interactive?: boolean }`, and the library exports the type
`TokenSourceOptions`. With `interactive: false`, the token helper gets no
terminal: it opens no browser, it waits for no person, and it stops after
90 seconds at most. A token that it cannot renew alone is the error
`not_authenticated`. When the program does not give the option, the value is
`process.stdin.isTTY === true`, as before.

### Fixed: the library texts name the bins

A command that a program runs through the library returned texts with a bin
placeholder (`{auth-bin}`, `{read-bin}`, `{write-bin}`, `{bin}`), because only
the CLI and the MCP server filled them. The registry of the library (`commands` and `createWriteCommands`) now
fills them with the bin names of the packages: the `message` of each error, the
texts of `meta`, and the `note` of an answer. The other fields of an answer are
data from Microsoft 365 and do not change.

### Changed: a recipient address is checked before the write

- `create-mail-draft`, `update-mail-draft` and `create-forward-draft` refuse an
  address of `--to-recipients`, `--cc-recipients` or `--bcc-recipients` that has
  not the form of a mail address: one `@`, no space, and a dot in the part
  after the `@`. Before, Graph made a draft with a recipient such as
  `not-an-address`, because it does not check the address of a draft.
- `create-calendar-draft` and `update-calendar-draft` do the same check on
  `--planned-attendees`.
- The error code is `invalid_recipient`. The text names the option and the
  position of the bad address in the list, and no address. The check runs
  before the first Graph call, so the refusal comes with no session too.
- An empty value still clears a recipient list of `update-mail-draft` and
  still removes the line of the planned attendees. Spaces around an address
  and empty items are still dropped. A display name (`Name <a@example.com>`)
  is refused: give the address alone.

### Fixed: the source of a To Do attachment id

- The id of `remove-todo-task-attachment --attachment-id` comes from
  `list-todo-task-attachments` of the read bin, a new command. The docs and
  the error `todo_attachment_not_found` named `get-todo-task --expand
  attachments`, which returns no `attachments` field.

### Fixed: the text of a network error, and a JSON file as a source

- The text of a network error names the method, the host and the path of the
  request, and never the query. Before, a failed download gave the full URL
  with its temporary access value (`tempauth`).
- The 3 PDF conversions read a file with the content type `application/json`
  as its bytes. Before, the client parsed these bytes as a Graph answer, and
  the conversion failed with "unexpected envelope".

### Fixed: the hint of a refused sharing link

The `accessDenied` hint names the causes of a refused OneDrive or SharePoint
sharing link (`resolve-drive-share-link` of the read bin): the link is only for
specified persons, the owner removed it, or it expired. The hint tells you to
open the link in a browser with the same account. If the browser shows "You
need access", get access from the owner. The error code stays `accessDenied`.

### Changed: the hint of a sign-in session that ended

When the token helper of `@ask-marcel/office-auth` says that the sign-in session
ended (Microsoft limits it to about 24 hours after the browser sign-in, and a
sign-in policy of the organization can make it shorter), the
error names `cause session_ended`, and the hint tells you to run a plain
`ask-marcel-office-auth login`, with `--renew` if it opens no browser. The error codes stay `not_authenticated` and
`secondary_token_unavailable`.

### Added: create-mail-folder

- `create-mail-folder --name` makes a mail folder at the top of the mailbox,
  or in `--parent`: a well-known name, a path of folder names from the top, a
  folder name at the top or a folder id. The folder resolution is that of the
  mail state commands.
- Before any write, the plan refuses a parent that is, or is in, Deleted
  Items, Recoverable Items, Junk Email or Outbox (`folder_refused`), a name
  that the parent has already, with no case (`folder_exists`), and a name that
  is empty, longer than 255 characters, or has `/`, `\` or a control character
  (`invalid_folder_name`).
- `--dry-run` shows the parent and the name. The output gives the id of the
  new folder in `after.folderId`.
- The undo deletes the folder, only if it has no message and no child folder,
  and its name and its parent did not change. If not, the undo passes over it
  (`changed`).
- The command is in the `mail-state` class: over MCP it runs on
  `run-write-command`.
- Write package now: 47 commands, 51 entries in `help-json`, 10 commands in the
  `delete` class, `run-write-command` runs 37, 255 commands in the directory.

### Added: the Planner commands

- `create-planner-bucket --plan --name`, `update-planner-bucket --bucket-id`
  (`--name`, `--after`, `--first true`) and `delete-planner-bucket
  --bucket-id`. A plan and a bucket are found by name (no case) or id. The
  delete refuses a bucket that has tasks (`planner_bucket_has_tasks`): delete
  or move the tasks first. A live run found that Planner keeps the task of a
  deleted bucket, with the id of a bucket that is gone.
- `create-planner-task --plan --bucket --title`, `update-planner-task
  --task-id` and `delete-planner-task --task-id`, with the options of the
  user's script: `--due`, `--start` (days, `none` removes one), `--status`,
  `--percent`, `--priority`, `--labels` (keys or label names), `--assign`,
  `--unassign` and `--bucket`. An assignment to you needs nothing; a change of
  the assignment of another person needs `--notify-others true`, as Planner
  notifies that person. The dry-run shows each person. The undo of a delete
  makes the task again with a new id, and assigns another person again only
  when the delete had `--notify-others true`.
- `update-planner-task-details --task-id` with `--description` (plain text,
  Graph v1.0), `--notes-html` (HTML, Graph beta, decision D7), `--preview` and
  `--checklist-file` (one item on each line, `[x] ` for a checked item). A
  description with notes is refused, as Graph refuses it.
- `add-planner-checklist-item`, `update-planner-checklist-item` and
  `remove-planner-checklist-item`: an item is its id or its exact title.
- `add-planner-task-link --url` and `remove-planner-task-link --url`: the key of
  a reference is its URL with `%`, `.`, `:`, `@` and `#` encoded, as Graph asks.
- `add-planner-task-file --file` puts a local file into the folder "Planner
  attachments" of your OneDrive and links it to a task of a plan that is not of
  a group. A group plan is refused: Planner keeps its files in the document
  library of the group, which the token cannot write.
- `update-planner-plan --plan` with `--name` and `--label-names`
  (`category1=Red,category2=`). No command creates a plan or writes a comment.
- Each change sends the ETag of the item as `If-Match` and asks for the item in
  the answer (`Prefer: return=representation`). A change of the item between
  the last read and the write gives `planner_item_changed`, and nothing
  changes. The write port of core takes `representation: true` on a PATCH for it.
- `delete-planner-bucket` and `delete-planner-task` are in the `delete` class
  (MCP tool `run-destructive-command`); the 12 other Planner commands are in
  the `task-write` class.
- The words of the `delete` class name the Planner task and the empty Planner
  bucket. The words of `task-write` say that the file of a Planner task goes
  into the OneDrive of the user.
- Write package now: 46 commands, 50 entries in `help-json`, 10 commands in the
  `delete` class, `run-write-command` runs 36, 254 commands in the directory.

### Added: the calendar drafts

- `create-calendar-draft --subject --start --end` makes a draft of a meeting in
  your calendar: an event with NO attendees, so Graph sends no invitation. The
  subject gets the prefix `[DRAFT] ` (once). `--planned-attendees` puts the
  addresses into the body as text only ("Planned attendees (NOT invited):
  ..."). `--teams true` adds a Teams link. `--body` or `--body-file` gives the
  text. `--all-day`, `--location`, `--show-as`, `--categories` and
  `--reminder` set the other fields. The times are in the time zone of the
  mailbox; a time that is not a day of the calendar and an end that is not
  after the start are refused. The undo deletes the event.
- `update-calendar-draft --event-id` changes the fields of a calendar draft. A
  new body keeps the planned attendees and the Teams link, and new planned
  attendees keep the text. The undo writes the fields of before back.
- `delete-calendar-draft --event-id` deletes a calendar draft. Over MCP it runs
  on `run-destructive-command`. The undo makes the event again from the run
  journal, with a new id and, for an online meeting, a new Teams link.
- Each calendar draft has a hidden mark of this CLI (an extended property). The
  update and the delete read the event first and refuse, before any write, an
  event with no mark, with attendees, of another organizer, of a series, or
  with no prefix `[DRAFT] `. They read it again just before the write and pass
  over an event that got attendees. The undo checks do the same.
- No command can send a meeting invitation or an answer. The write graph
  refuses a POST or a PATCH to an event whose body has attendees
  (`invitation_refused`), and a change to `cancel`, `accept`, `decline` and
  `tentativelyAccept` of an event (`send_refused`), before any request.
- A new write class `calendar-draft` (not destructive) for the create and the
  update.

### Added: the attachments and the body files of a mail draft

- `add-mail-draft-attachment --message-id --file` attaches a local file of at
  most 150 MB to an unsent draft. A file of 3 MB or more goes through an upload
  session. The attachment gets the content type of its extension. The dry-run
  warns of a name that the draft has already and of a mail above 25 MB. The undo
  removes the attachment.
- `remove-mail-draft-attachment --message-id --attachment-id` removes one file
  attachment of an unsent draft. The run journal keeps the bytes of the file
  (at most 25,000,000 bytes), so its undo attaches the file again, with a new
  id. An attached item, a link and an inline picture of the body are refused,
  because the undo cannot make them again. Over MCP it runs on
  `run-destructive-command`.
- Both attachment commands read the message first, and refuse a message that is
  not a draft and a draft in the Outbox before any write. They read the draft
  again just before the write.
- `--body-file <path>` on `create-mail-draft`, `create-reply-draft`,
  `create-forward-draft` and `update-mail-draft`: the body text comes from a
  local UTF-8 file of at most 1,000,000 bytes (a byte order mark is removed),
  in place of `--body-content` or `--comment`. The file and the text option
  together are refused. The undo of each command stays as it is.

### Fixed

- `set-mail-flag --due 2026-13-01` refuses the day with the words of the option.
  Before, the command stopped on a `RangeError`.

### Added: the To Do commands

- Tasks: `create-todo-task`, `update-todo-task` and `complete-todo-task` set the
  title, the note, the status, the importance, the due and start days, the
  reminder and the categories. A date is in the time zone of the mailbox, and
  `none` removes it. `--reminder none` turns the reminder off and removes its
  time.
- A date that a command writes back keeps its day in each time zone: the copy
  of `move-todo-task`, and the undo of an update, of a move and of a delete.
  The command reads the dates in the time zone of the mailbox, and refuses
  before any write when Graph gives them in another zone
  (`todo_dates_not_in_zone`).
- `move-todo-task` moves a task to another list. Graph has no move: the command
  copies the task with its steps, linked resources and attachments, and deletes
  the original only after the full copy. A copy that fails is deleted again,
  and the original stays. The task gets a new id, which the output gives.
- `delete-todo-task` deletes a task. The run journal keeps a full copy, the
  bytes of its attachments too, so its undo creates the task again (with a new
  id).
- Steps: `add-todo-task-step`, `update-todo-task-step` and
  `delete-todo-task-step`.
- `add-todo-linked-resource` links a resource (a mail, a web page) to a task.
- Attachments: `add-todo-task-attachment --file` attaches a local file of at
  most 25 MB, and `remove-todo-task-attachment` removes one. The run journal
  keeps the bytes of a removed file, so its undo attaches it again.
- Lists: `create-todo-list` and `update-todo-list`. No command deletes a list,
  so the undo of `create-todo-list` keeps the list and says so.
- `apply-todo-ops --file` applies a batch of ops (add, update with new steps,
  move, delete) from a local JSON file, the form of the edit script. One wrong
  op refuses the whole file before any change, and a refusal never quotes the
  file.
- `--list` and `--to` take the name of a list or its id. Each id from a param or
  a file is checked before it goes into a Graph path.
- Each To Do command takes `--dry-run`, and each run has an undo. An undo that
  makes an item again gives it a new id, and the dates of creation are not
  kept. The undo passes over a task that changed after the run.
- Over MCP, the commands that delete or move a task, a step or an attachment,
  and `apply-todo-ops`, run on `run-destructive-command`.

### Added: the mail state commands

- `move-mail-message` moves one or more messages to a folder: `--message-id`
  (ids separated by commas) or `--ids-file` (a local text file, one id on each
  line), at most 1000 messages in one run. `move-mail-thread` moves the
  messages of one conversation that are in a folder to another folder.
- `mark-mail-message --read true|false` marks messages read or unread.
- `set-mail-flag` sets the follow-up flag (`flagged`, `complete`,
  `notFlagged`), with an optional due day for a flag.
- `set-mail-categories` replaces the categories of a message.
- `delete-mail-draft` moves an unsent draft to Deleted Items. It refuses a
  message that is not a draft. It is the one command that puts a message in
  Deleted Items.
- A folder is a well-known name, a path of folder names, a name at the top, or
  an id. A move into Deleted Items, Recoverable Items, Junk Email or Outbox, or
  into a folder in one of them, is refused (`folder_refused`).
- Each of these commands takes `--dry-run`, which shows the current folder of
  each message, and each run has an undo. A moved message gets a new id: the
  output shows the id before and after, and the undo of a move shows the new id
  in `now`.
- A message that is not there, that moved or changed between the plan and the
  write, or that needs no change, is in `skipped`, with the reason. A write that
  Graph refuses is in `failed`, and the other messages still change.
- Each id from a param or a file is checked before it goes into a Graph path
  (`invalid_id`).
- The MCP server gets `run-destructive-command`, the one run tool with the
  destructive mark. It runs `delete-mail-draft`. `run-write-command` refuses it,
  and stays not destructive.

### Added: dry-run, run id and undo of the draft commands

- The four draft commands take `--dry-run` (MCP: `dryRun: true` on
  `run-write-command`). A dry-run does the reads that the command needs and no
  write, and shows each change: its `action`, its `target` and the ids `before`
  it.
- A run that is not a dry-run adds `runId` and `changes` (the ids before and
  after each change) to the output. The run journal keeps the run 30 days in
  `~/.ask-marcel/runs/`, one file for each run. Each write removes the older
  runs.
- `undo <runId>` shows the undo of a run, and `undo <runId> --apply` does it.
  The undo of a new draft moves it to Deleted Items. The undo of
  `update-mail-draft` writes back the fields as they were. The undo passes over
  a message that is no longer a draft or whose `changeKey` changed after the
  run, and reports it. A run that is fully undone cannot be undone again.
- The MCP server gets the tools `undo` (read-only) and `undo-apply` (marked
  destructive).
- The PDF conversions have no dry-run and no undo: they leave nothing in the
  tenant.

### Changed since ask-marcel-office-cli 2.8.0

If you used `ask-marcel-office-cli` 2.8.0, these changes apply to you:

- The bin is `ask-marcel-office-write`, not `ask-marcel-office`.
- The three PDF conversions are write commands now, next to the four
  mail-draft commands. They upload the attachment to a temporary OneDrive file,
  and each one declares `Files.ReadWrite` in `scopesRequired`.
- The sign-in is in `@ask-marcel/office-auth` (`ask-marcel-office-auth login`).
  `scopes-check` is gone: use `ask-marcel-office-auth status`.
- `update` is gone. Update with `npm i -g ask-marcel-office-cli@latest`.
- The MCP server has six tools: `list-commands`, `get-command-docs`,
  `run-write-command`, `run-destructive-command`, `undo` and `undo-apply`.
- `help-json` and `commands.json` give `effect` for each command, not
  `mutates`. The commands of 2.8.0 have `draft` or `transient-upload`.
- A text error has a `code:` line under the `error:` line.
- When Graph refuses the basic token with a 401 (`InvalidAuthenticationToken`
  or `TokenExpired`), the bin sends the request one more time with a newer
  token.
- A POST or a PATCH that Graph answers with 202 or 204 and no body is a
  success. Before, it gave a `network_error`.
- The library is new: `commands`, `createWriteGraph`,
  `createEnvThenHelperTokenSource`, `createWriteClient` and four types.

### Fixed: the MCP parameter keys (QA of 2026-11-16)

- The MCP `params` take the flag name that the docs show (`body-content`, with or
  without `--`) and the camelCase key (`bodyContent`). Before, only the camelCase
  key ran, and the error named the key that it refused. One parameter in two
  spellings fails with `duplicate_parameter`.
- The MCP `params` take a number or a boolean as a value. Before, a number
  failed with MCP error -32602.

### Added: the base for the next write commands

- `patch` and `delete` of the write graph take an optional `{ ifMatch }`, sent
  as the `If-Match` header. Planner refuses a change with no ETag of the item.
  A call with no `ifMatch` sends no `If-Match`, as before.
- `patch` also takes `api: 'beta'`, which sends the PATCH to Graph beta. Only
  `/planner/tasks/{task-id}/details` can use beta (the HTML `notes` of a
  Planner task). A beta PATCH of another path is refused before any request,
  with the code `beta_refused`.
- No command can send mail. The write graph, and the write view that each command gets, refuse,
  before any request, a POST, PATCH or DELETE to a path that ends in `send`,
  `sendMail`, `reply`, `replyAll` or `forward` (in any case), and a `$batch`.
  The code is `send_refused`. `createReply`, `createReplyAll` and
  `createForward` make drafts, so they stay permitted.
- Two write classes for the next commands, not used by a command yet:
  `mail-state` (a state change of a mail message) and `task-write` (a write to
  a To Do or Planner item). Neither is destructive.

### Added: the write commands, the bin, the MCP server and the library

The write commands moved here from `ask-marcel-office-cli` 2.8.0 (phase 5 of the
package split), with the write bin and the write package in place of the old
names. Their Graph calls are the same as in 2.8.0. The list above gives the
answers that changed.

- The 7 write commands: `create-mail-draft`, `create-reply-draft`,
  `create-forward-draft` and `update-mail-draft` (unsent drafts only), and
  `convert-mail-attachment-to-pdf`, `convert-calendar-event-attachment-to-pdf`
  and `convert-group-post-attachment-to-pdf` (a temporary OneDrive file that the
  command deletes). Each command runs on the write graph alone.
- The bin `ask-marcel-office-write` with the 7 commands, `docs`, `help-json` and
  `mcp`. `help-json` lists these 10 entries. A read command answers with the
  read package and its command line.
- The sign-in: the `ASKMARCEL_TOKEN_<TIER>` variables, else the token helper of
  `@ask-marcel/office-auth`. The bin keeps no token cache and writes no locator
  file.
- `mcp`, the MCP server `ask-marcel-office-write` with three tools:
  `list-commands`, `get-command-docs` and `run-write-command`. A read command
  gets a pointer to `ask-marcel-office-read mcp`.
- The library exports `commands`, `createWriteGraph`,
  `createEnvThenHelperTokenSource`, `createWriteClient` and the types `Command`,
  `WriteGraph`, `TokenSource` and `Result`. `dist/index.js` loads no logger,
  commander, MCP SDK or update notifier.
- `./commands.json`: the command manifest of the 7 commands.
- Runtime dependencies: `update-notifier` and `zod`. The bundle keeps both
  external.

### Added: the package skeleton

The workspace folder, its checks and its build. The bin answers `--version`;
the library exports the `Result` type. No command yet.
