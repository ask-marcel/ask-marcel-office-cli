# Dry-run, run journal and undo of the write commands

This page is for a developer who adds a write command to `write/`. It tells how
the command gets `--dry-run`, a run id and an undo. The user side is in
[write/USAGE.md](../write/USAGE.md#dry-run-and-undo).

## How it works

A write command that can be undone exports a `plan` beside `execute`
(`core/src/use-cases/commands/write-plan.ts`):

1. The plan gets the read members of the graph only (`get`, `getBinary`,
   `fetchUrl`). It checks the params, does the reads that it needs, and returns
   the changes that it will make (`PlannedChange`: `action`, `target`, and the
   ids `before`) and an `apply`.
2. `apply(graph)` makes the writes. It returns the answer of the command and
   each change made (`AppliedChange`): the ids `before` and `after`, and the
   `undo` step (`{ kind, data }`, plain JSON).
3. With `--dry-run` (CLI) or `dryRun: true` (MCP `run-write-command`), the
   shell shows the changes and never calls `apply`.
4. Without it, the shell calls `apply`, gives the run a run id, saves the run
   in the journal, and removes the runs older than 30 days
   (`core/src/use-cases/commands/record-run.ts`).
5. `undo <runId>` reads the run back (`run-record.ts`) and gives each undo step
   to the handler of its `kind` (`undo-run.ts`). The handler `check` reads the
   item, and `apply` reverses the change. With no `--apply`, the undo only
   shows what it would do.

The run journal, the run id and the undo are generic. A command gives only its
plan and the undo handlers of its kinds.

## Add dry-run and undo to a new command

1. Write `plan` in the command module and export it beside `execute`,
   `meta` and `schema`. The registry (`write/src/use-cases/commands/write-commands.ts`)
   binds it to the write graph and to the refusal of unknown params. The
   command keeps its own `execute` for the library.
2. In the plan, make the same checks as `execute` before its first write, so
   that a dry-run refuses what a run refuses.
3. Give `meta.undo` a sentence that completes "the undo ...", for example
   `moves the draft to Deleted Items (...)`. A command has `meta.undo` exactly
   when it has a plan. The docs page, `--help` and `help-json` show it.
4. For each new kind of undo step, add a handler to `undoHandlers` in
   `write-commands.ts`:
   - `check(reads, data)` answers `ready`, `changed` or `missing`. Answer
     `ready` only when the item is as the run left it (compare a version: a
     `changeKey`, an ETag or the last modified time). The undo passes over a
     `changed` or `missing` item and reports it.
   - `apply(graph, data)` reverses the change. Check the shape of `data` with
     zod: the journal is a file that a person can edit. Refuse an id that is
     not an id before it goes into a Graph path.
5. A batch command (for example with `--ids-file`) returns one change for each
   item. The undo reverses them last first. The plan can return `skipped`: the
   items that need no change or that are gone, each with its `target`, its ids
   `before` and a `reason`. The dry-run shows them. The writes of a batch go on
   after a failed item and return the changes made, so that the run journal
   keeps them for the undo (`write/src/use-cases/commands/mail-batch.ts`).
6. An undo that gives the item new ids (a mail message that moves back) answers
   `{ now: { ... } }` from `apply`, and the undo outcome shows `now`.
7. An undo that makes an item and then writes again can be killed in between.
   `apply` gets `progress` as its third argument: `keep(data)` puts how far it
   is into the run journal at once, and the next undo of the run gets it in
   `kept`, with its time (`write/src/use-cases/commands/todo-earlier-undo.ts`).
   Give its undo step `keepsProgress: true`, so that the record gets version 2.
   Delete nothing when it is not proved that the copy is there and the old item
   is gone: an error on a delete proves nothing when Microsoft gave no answer
   or a server error (5xx).
   An undo that makes a deleted thing again uses `makeAgain`
   (`write/src/use-cases/commands/undo-make-again.ts`): tell it where to look for
   the thing and how to make it, and add its world to
   `write/src/test-helpers/made-again-worlds.ts` for the test that kills it at each step.
8. A command that makes an item and then writes again can be killed too, before
   its run has a record. `apply` gets `notes` as its second argument: a note for
   each change, one process at a time, with the same progress
   (`core/src/use-cases/commands/work-notes.ts`, `todo-move.ts`). End the note
   when the change is made or nothing of it is left.
9. Write the tests with fakes: the dry-run makes no write, the run gives a run
   id, the undo reverses the change, and the undo passes over an item that
   changed. `write/src/test-helpers/mailbox-fake.ts` and
   `core/src/test-helpers/run-journal-fake.ts` help.

The four mail draft commands are the reference
(`write/src/use-cases/commands/draft-runs.ts`). The mail state commands are the
reference for a batch (`mail-batch.ts`, `mail-move-write.ts`,
`mail-field-write.ts`). The To Do commands are the reference for a write of
more than one change in one op, and for an undo that makes an item again
(`todo-batch.ts`, `todo-copy.ts`, `todo-task-undo.ts`, `todo-item-undo.ts`).
The attachment commands of a mail draft are the reference for a guard that
reads the item before each write and in each undo check.
The calendar drafts are the reference for a guard that a hidden mark on the
item proves, and for a write whose answer is read back
(`calendar-draft-ops.ts`, `calendar-draft-undo.ts`).
The Planner commands are the reference for a change that sends the ETag of
the item and asks for the item in the answer (`planner-patch.ts`,
`planner-undo.ts`).

## The undo of the To Do commands

| Kind | Change | What the check compares | What the undo does |
|:--|:--|:--|:--|
| `delete-created-todo-task` | create a task | `lastModifiedDateTime` | deletes the task |
| `restore-todo-task-fields` | update, complete | the fields that the run set | writes the fields of before back |
| `move-todo-task-back` | move a task | `lastModifiedDateTime`, and the list of before is there | copies the task back, then deletes the moved task (new id). It keeps its progress in the journal, so a killed undo leaves no second copy |
| `recreate-todo-task` | delete a task | the list is there | creates the task again from the copy in the journal (new id). It keeps its progress in the journal, as the undo of a move does |
| `delete-created-todo-step` | add a step | the text and the check mark | deletes the step |
| `restore-todo-step` | update a step | the text and the check mark | writes them back |
| `recreate-todo-step` | delete a step | the task is there | adds the step again, at the end (new id) |
| `delete-created-todo-link` | add a linked resource | the fields that the run set | deletes the linked resource |
| `delete-created-todo-attachment` | add an attachment | the name (Graph lists another size than the size of the file) | removes the attachment |
| `reattach-todo-file` | remove an attachment | the task is there | attaches the bytes in the journal again (new id) |
| `restore-todo-list-name` | rename a list | the name that the run gave | gives the name of before back |
| `todo-list-created` | create a list | none | refuses: no command deletes a list |

A To Do step and a linked resource have no date of change, so their check
compares their fields. The undo of an update compares only the fields that the
run set, so a later change of a step (which changes the
`lastModifiedDateTime` of its task) does not stop it.

Graph limits that the To Do commands meet:

- Graph has no move of a task. A move is a copy, then the delete of the
  original. The copy gets new ids for the task, its steps and its attachments,
  and the dates of creation and the date a step was checked are lost.
- The steps, the linked resources and the attachments of a task are read in one
  page. A task with a next page is not copied (`todo_copy_too_large`).
- A deleted item cannot come back with its id. The undo makes a new item.
- The journal of `delete-todo-task` and `remove-todo-task-attachment` holds the
  bytes of the attachments (base64), up to 25 MB for each file.

## The undo of the attachment commands of a mail draft

| Kind | Change | What the check compares | What the undo does |
|:--|:--|:--|:--|
| `delete-draft-attachment` | add an attachment to a draft | the message is an unsent draft out of the Outbox, and the attachment is there with its name | removes the attachment |
| `reattach-draft-file` | remove an attachment of a draft | the message is an unsent draft out of the Outbox | attaches the bytes in the journal again (new id) |

The ops of these commands run on the op engine of the To Do commands
(`todo-batch.ts`, `mail-attachment-add.ts`, `mail-attachment-remove.ts`,
`mail-attachment-undo.ts`). The guard (`mail-draft-reader.ts`) reads
`isDraft` and `parentFolderId` of the message, and the id of the Outbox. The
same ops and undo run for the attachments of a calendar draft: a host
(`draft-attachment-host.ts`) gives the path of the attachments, the ids, the
guard and the undo kinds of each draft. The host of a calendar draft is in
`calendar-draft-attachments.ts`, and its kinds are in the table of the
calendar drafts below.

Graph limits that these commands meet:

- The list of the attachments gives a `size` that is 170 to 200 bytes larger
  than the file (169 and 190 bytes in the live run of 2026-11-19). The check of an added attachment compares the name only.
- `GET .../attachments/{id}` gives `contentBytes`, in some answers wrapped in
  `value`. The remove reads both forms.
- An attached item (`itemAttachment`), a link (`referenceAttachment`) and an
  inline picture of the body cannot be made again from the journal, so the
  remove refuses them. The journal keeps a file of at most 25,000,000 bytes,
  the same limit as for To Do.
- An upload session can end with no `Location`, so with no id. The add then
  finds the new attachment by its name among the attachments that were not
  there before.
- A removed attachment cannot come back with its id. The undo makes a new one.

`--body-file` on the four draft commands and the calendar drafts changes no undo: the file is read
before the checks of the command, and its text goes into `--body-content`,
`--comment` or `--body`. `--comment-file` on `update-mail-draft` puts its text into `--comment`
in the same way (`write/src/use-cases/commands/draft-body-file.ts`).

## The undo of the calendar drafts

| Kind | Change | What the check compares | What the undo does |
|:--|:--|:--|:--|
| `delete-created-calendar-draft` | create a calendar draft | the guard (below), the fields that the run set (with the recurrence) and the body text that it wrote | deletes the event, or the whole series |
| `restore-calendar-draft-fields` | update a calendar draft | the guard, the fields that the run set (with the recurrence) and the body text that it wrote | writes the fields of before back (the body of before as HTML, with its Teams block, and the recurrence of before, or `null` for a single event) |
| `recreate-calendar-draft` | delete a calendar draft | none | creates the event again from the copy in the journal, with the mark (new id). A series comes back with the same recurrence, and `now.lost` says that the changes of single dates and the old Teams link are lost. The files of the event do not come back: the plan of the delete warns of them |
| `delete-calendar-draft-attachment` | add an attachment to a calendar draft | the guard, and the attachment is there with its name | removes the attachment |
| `reattach-calendar-draft-file` | remove an attachment of a calendar draft | the guard | attaches the bytes in the journal again (new id) |

The guard (`write/src/use-cases/commands/calendar-draft-reader.ts`) reads the
event with its hidden mark, an extended property of this CLI
(`String {6b1f3c2e-9d47-4e8a-a5c1-3f20d7b9e461} Name askMarcelCalendarDraft`).
It refuses an event with no mark, with one attendee or more, of another
organizer, one date of a series (an occurrence or an exception), or with no
prefix `[DRAFT] `. It accepts a series master. In a check, a refusal of
the guard is `changed`: the undo never changes or deletes a meeting with
attendees. The mark stays on the event, so the guard needs no run journal and
holds after 30 days.

Graph limits that the calendar drafts meet:

- Graph sends an invitation to each attendee of an event that a POST creates
  or a PATCH changes, and a cancellation when an event with attendees is
  deleted. The write view of core refuses an event write with attendees
  (`invitation_refused`) and the calendar actions that send mail (`cancel`,
  `accept`, `decline`, `tentativelyAccept`, `forward`: `send_refused`).
- The answer of a POST or a PATCH gives the times in the zone of the request,
  and a GET in UTC (live run of 2026-11-19). So the ops read the event back
  after the write, and the journal keeps the values of that read.
- Exchange changes an online meeting a few seconds after its create: it adds
  the Teams join block to the body and, with no location given, sets the
  location to the Teams meeting. The checks compare neither the Teams block
  nor a field that the run did not set.
- A body with no Teams block makes Exchange remove the Teams meeting, so a new
  body of an online meeting keeps the block of before (HTML).
- Only an online meeting has a Teams block: the last "Microsoft Teams meeting"
  title, with the line of underscores just before it. The text of another
  event stays whole, whatever words it holds.
- A deleted event cannot come back with its id or its Teams link. The undo
  makes a new event with a new id and, for an online meeting, a new Teams link:
  the old link does not work any more. The body comes back as plain text (the
  text of the user and the planned attendees), so its formatting is lost.

## The undo of the Planner commands

| Kind | Change | What the check compares | What the undo does |
|:--|:--|:--|:--|
| `delete-created-planner-item` | create a bucket or a task | the fields that the run set, as the answer of Planner gave them; for a task also its counts of checklist items and references and `hasDescription`; for a bucket also that it has no task | deletes the item with the ETag of its read |
| `restore-planner-fields` | update a bucket, a task, the details of a task, a checklist item, a link, the name or the label names of a plan | the fields and the entries of a map (assignments, labels, checklist, references, label names) that the run set, as the answer of Planner gave them | writes the values of before back with the ETag of its read |
| `recreate-planner-bucket` | delete an empty bucket | that the plan is there | makes the bucket again (new id) between the buckets that were next to it |
| `recreate-planner-task` | delete a task | that the plan is there | makes the task again from the copy in the journal (new id), then its details |
| `delete-uploaded-planner-file` | the file of `add-planner-task-file` | the `cTag` (content) of the file in OneDrive | moves the file to the recycle bin of OneDrive |

The ops are in `write/src/use-cases/commands/planner-patch.ts`,
`planner-create.ts`, `planner-delete.ts`, `planner-task-copy.ts` and
`planner-file.ts`, and the handlers in `planner-undo.ts`. The values that a
check compares and the PATCH that an undo sends come from
`write/src/domain/planner-snapshot.ts`. Each change sends the ETag of the item
(`@odata.etag`) as `If-Match` (`WriteOptions.ifMatch` of the write port), and a
412 of Planner gives `planner_item_changed`.

An assignment of a person other than the user needs `--notify-others true`,
in a run and in its undo: Planner sends that person a notification. So a
removal of another person needs it too (its undo assigns the person again),
and the undo of a delete assigns another person again only when the delete
had it. The journal keeps that consent in the copy of the task.

Graph limits that the Planner commands meet:

- A PATCH or a DELETE needs `If-Match`. A PATCH answers 204 with no body,
  unless the request asks `Prefer: return=representation` (the write port
  sends it with `representation: true`). The ops ask for it, so the journal
  keeps the values that Planner kept, and no read just after the write is
  needed: Planner can answer such a read with old data.
- The HTML `notes` of a task are on Graph beta only, and "setting both
  description and notes is an error". The details PATCH with notes is the one
  beta path (`core/src/domain/beta-patch.ts`). Graph v1.0 reads no notes, so
  the checks compare the plain `description` that Planner keeps with them, and
  the undo writes the description of before back: the HTML formatting of the
  notes is lost.
- The key of a reference is its URL with `%`, `.`, `:`, `@` and `#` encoded
  (OData does not permit them in a property name), `%` first
  (`write/src/domain/planner-reference.ts`).
- A checklist item has a key that the client makes. The undo of a removed item
  gives it a new key.
- A DELETE of a bucket with tasks: Planner kept the task, with the `bucketId`
  of the deleted bucket (live on 2026-11-19, on a plan of the user, the task
  was still there 8 minutes later). So `delete-planner-bucket` refuses a
  bucket with tasks (`planner_bucket_has_tasks`), and each delete of a bucket
  has an undo. The tasks of a bucket come in pages: an empty first page with a
  next page counts as a bucket with tasks.
- A deleted task cannot come back with its id. The comments, the dates of
  creation and completion and the order hint of the task are lost.
- Planner keeps the file of a task of a group plan in the document library of
  the group, which the token cannot write. `add-planner-task-file` refuses a
  group plan (`planner_group_plan_file`), and puts the file of another plan in
  the OneDrive of the user.

## The undo of create-mail-folder

| Kind | Change | What the check compares | What the undo does |
|:--|:--|:--|:--|
| `delete-created-mail-folder` | create a mail folder | the name, the parent, the number of messages and of child folders | deletes the folder, only while it has no message and no child folder |

The journal keeps `{ folderId, name, parentFolderId }` of the new folder
(`write/src/use-cases/commands/mail-folder-create.ts`). The check reads
`displayName`, `parentFolderId`, `childFolderCount` and `totalItemCount`. A
folder that a person renamed, moved or filled is `changed`, and the undo leaves
it. A live run of 2026-11-20 found the deleted folder neither at the top of the
mailbox nor in Deleted Items.

## Local files

A command that reads a local file that a param names (`--ids-file`, `--file`,
`--body-file`, `--checklist-file`) gets a file reader as the third argument of `execute` and of
`plan` (`LocalFileReader`). It reads with
`readLocalFile(files, path, maxBytes)`
(`core/src/use-cases/commands/read-local-file.ts`), which refuses a folder, a
file above the limit and a missing reader (`local_files_unavailable`). The CLI
and the MCP server of the write bin give the reader of this runtime
(`write/src/composition/write-files.ts`). A library caller gives one or none.

## The destructive mark

A command whose effect is destructive (`delete` in `WRITE_EFFECTS`,
`core/src/use-cases/commands/command-effect.ts`) runs over MCP on
`run-destructive-command`, the one run tool with `destructiveHint: true`.
`run-write-command` refuses it, and the other way round
(`core/src/composition/mcp-run-tools.ts`). A new delete command takes the
effect `delete`, and it is on that tool.

## The run journal

| Item | Value |
|:--|:--|
| Folder | `~/.ask-marcel/runs/` (`runJournalFolder(home)` in `core/src/infra/run-journal-files.ts`) |
| File | `<runId>.json`, one for each run, mode 0600, written whole (a temp file, then a rename) |
| Run id | `YYYYMMDDTHHMMSSZ-<8 hex>`: the UTC second of the run, then 8 random hex digits (`core/src/domain/run-id.ts`) |
| Time kept | 30 days (`RUN_RETENTION_DAYS`). Each recorded run removes the older runs by their file names |
| Record | `{ version: 1 or 2, runId, command, startedAt, changes: [{ action, target, before, after, undo: { kind, data, keepsProgress? }, undoneAt?, undoProgress?: { at, data } }] }` |
| Version 2 | A record with an undo that keeps its progress. CLI 3.2.0 (write 1.2.0) and older refuse it with `run_unreadable`: they do not know the progress. A record of version 1 stays usable here |
| Note | `work-<hash of the change>.json`, only while a command with `notes` works, and after it was killed. The next run of the same change reads it. Removed after 30 days with the runs |
| Lock | `<runId>.<n>.lock`, only while an undo with `--apply` works (`core/src/infra/run-lock-files.ts`). The highest number is the lock. One of a process that no longer runs holds nobody back: the next undo takes the next number |

The journal holds tenant data (ids, subjects, bodies, and the bytes of a
removed attachment, the copy of a deleted calendar draft or Planner task). No code writes it to a
log.

## Error codes

| Code | When |
|:--|:--|
| `dry_run_unsupported` | `--dry-run` on a command with no plan (MCP only: the CLI has no flag there) |
| `invalid_run_id` | The run id does not have the form of a run id |
| `run_expired` | The run is older than 30 days |
| `run_not_found` | The journal has no such run |
| `undo_running` | Another undo of the run is at work, or the holder of the lock cannot be known (another computer, a file that is not readable). The message names the lock file |
| `run_unreadable` | The record does not have the record shape |
| `run_already_undone` | Each change of the run is undone |
| `journal_failed` | The journal could not be read |

An undo outcome has one status for each change: `will-undo`, `undone`,
`already-undone`, `changed`, `missing` or `failed`.
