# Live proofs

The tests of this repository run against fakes. These proofs run against a real
mailbox and a real OneDrive, so only the maintainer runs them, on his own
account. He runs them when he wants the result on record, for example around a
release. They are not a condition of a release, unless he decides so for that
release. The calendar proofs come first.

## Rules

1. Ground rules 1, 2 and 9 of [QA-PLAYBOOK.md](QA-PLAYBOOK.md) apply: a write
   touches only an object that the same run made.
2. Put the prefix `QA-PROOF` in each subject, file name, folder name, task and
   To Do list. A search for it finds what is left at the end.
3. Turn on only the group of the section, for one shell:
   `export ASKMARCEL_WRITE_COMMANDS=calendar` for section 1, `drive` for
   section 2, `todo,calendar` for section 3, and `unset` it for section 4. The
   switch file does not change. A dry-run and an undo need no switch.
4. For each write: run it with `--dry-run`, read the changes, run it, and look at
   the result in Outlook or OneDrive. For the undo: `undo <runId>`, then
   `undo <runId> --apply`, and look again. Some proofs need the object of a
   proof before them, so each section gives the order and says which undo waits.
5. No proof sends a mail or an invitation. Stop when one does, and report it as
   P1.
6. The result goes into the QA report (`.claude/qa-reports/`, which git ignores)
   as one line for each proof: the number, the date, the commit, pass or fail,
   and the error code. Write no subject, name, address, id or tenant in this
   file. In the last column of the tables below, write only the date and
   `pass` or `fail`.

In the tables, `write` is `ask-marcel-office-write`, `read` is
`ask-marcel-office-read` and `auth` is `ask-marcel-office-auth`.

## 1. Calendar drafts

Do C1 to C8 in this order. The undo of C1 and of C5 waits until the end of the
section. Do each other undo before the next proof.

| No. | Do | It passes when | Undo and cleanup | Result |
|:--|:--|:--|:--|:--|
| C1 | `write create-calendar-draft --subject "QA-PROOF weekly" --start <a Monday>T10:00 --end <the same day>T10:30 --repeat weekly --days monday,wednesday --count 4` | The calendar shows 4 dates, with the prefix `[DRAFT] ` and no attendees | Waits for C3 and C6. It removes the series | |
| C2 | `write create-calendar-draft --subject "QA-PROOF monthly" --start <day>T11:00 --end <day>T11:30 --repeat monthly --until <a day 3 months later>`, then `write create-calendar-draft --subject "QA-PROOF yearly" --start <day>T12:00 --end <day>T12:30 --repeat yearly --count 2` | The last date of each is right, in the time zone of the mailbox | The undo of each removes its series | |
| C3 | `write update-calendar-draft --event-id <series of C1> --count 6` | The series has 6 dates | The undo gives 4 dates back | |
| C4 | Make one more series with the command of C1 and the subject `QA-PROOF delete`, then `write delete-calendar-draft --event-id <that series>` | The series is gone, and no cancellation was sent | The undo makes the series again with a new id, but without its files. Then delete it in Outlook | |
| C5 | `write create-calendar-draft --subject "QA-PROOF files" --start <day>T14:00 --end <day>T14:30`, then `write add-calendar-draft-attachment --event-id <event> --file <a file below 3 MB>` | The file opens from the event in Outlook | The undo of the file, then attach it again for C7. The undo of the event waits for C7 | |
| C6 | `write add-calendar-draft-attachment --event-id <event of C5> --file <a file above 3 MB>` (the upload session), then the same with a small file and `--event-id <series of C1>` | The files open, and the small one is on each date of the series | The undo of each removes its file | |
| C7 | `write remove-calendar-draft-attachment --event-id <event of C5> --attachment-id <id>` | The file is gone from the event | The undo attaches it again, with a new id, and it opens | |
| C8 | The undo of C5 (the event), then the undo of C1 | The event and the series are gone | If an undo passes over the event, write down its reason, and delete the event in Outlook | |

## 2. OneDrive

Do D1 to D8 in this order. D1 makes the two folders, and D2 puts two files in the
first one. `<small>` and `<large>` are those files. The undo of D1 and of D2 waits
until D8. Do each other undo before the next proof.

| No. | Do | It passes when | Undo and cleanup | Result |
|:--|:--|:--|:--|:--|
| D1 | `write create-drive-folder --name QA-PROOF`, then `write create-drive-folder --name QA-PROOF-2 --parent-id <first folder>` | Both folders are there. The first command a second time is refused with `drive_name_exists` | Waits for D8: it works only on an empty folder | |
| D2 | `write upload-drive-file --file <file> --folder-id <first folder>`, one time below 4 MB and one time above | Both files open in OneDrive | Waits for D8 | |
| D3 | Change the small file on the computer, then `write upload-drive-file --file <the same file> --folder-id <first folder> --replace true` | The file has the new content, and the old version is in its history | The undo gives the old content back | |
| D4 | `write rename-drive-item --item-id <small> --name <new name>` | The new name shows | The undo gives the old name back | |
| D5 | `write move-drive-item --item-id <small> --to-folder-id <second folder>` | The file is in the second folder | The undo moves it back | |
| D6 | `write copy-drive-item --item-id <small> --to-folder-id <second folder>` | Both files are there, and the run waited for the end of the copy | The undo moves only the copy to the recycle bin | |
| D7 | D4 again. Then rename the file to a third name in the browser, and do the undo of the run | The undo passes over the file, says why, and the third name stays | None | |
| D8 | The undo of the large file of D2. Delete `<small>` in the browser. Then the undo of the second folder, then of the first | The large file and both folders are in the recycle bin | None | |

The undo of an upload compares the content tag of the file. The undo of D3 gives
`<small>` a new tag, so D8 proves the undo of D2 on `<large>`, which no other
proof changes.

## 3. The write run of the skill

The skill of the sister repository plans, applies and undoes a set of writes
(`write plan`, `write apply`, `write undo`). It takes To Do and Planner tasks,
calendar drafts and mail moves, and no mail draft. This repository holds only its
own part of the proof: each write of the batch has a run id here.

**A workspace that was filled from the real mailbox can move real mail.** Use a
test workspace. In the folder of its run, `moves.json` must hold no move
(`{ "version": 1, "moves": [] }`), and one `writes/<group>/ops.json` holds one new To
Do task and one calendar draft, each with the prefix. The README of the skill's
program gives the form.

| No. | Do | It passes when | Undo and cleanup | Result |
|:--|:--|:--|:--|:--|
| W1 | `write plan --collect <file> --workspace <folder>` | It prints a batch id and 2 planned lines, and nothing changed in Outlook | None | |
| W2 | Read the table `write-batch.md` of the run first: it must have those 2 lines and no mail move, else stop. Then `write apply --batch <id> --workspace <folder>` | The 2 items are there, each with the prefix | W4 | |
| W3 | The command of W2 a second time | No second copy of an item | None | |
| W4 | `write undo --batch <id> --workspace <folder>`, read what it shows, then the same with `--apply --all` | The 2 items are gone | Search for the prefix | |

In this table, `write` is the word of the skill's program, not
`ask-marcel-office-write`.

## 4. Smaller proofs

| No. | Do | It passes when | Undo and cleanup | Result |
|:--|:--|:--|:--|:--|
| S1 | `write create-planner-task --plan <a personal plan> --bucket <bucket> --title "QA-PROOF" --assign <another person> --notify-others true --dry-run`. The plan must not be shared with that person. **Keep `--dry-run`: without it, on a shared plan, Planner notifies a real person** | It is refused with `planner_assignee_not_in_plan`. Without `--notify-others true` the code is `planner_notify_others_needed` | None, it writes nothing | |
| S2 | `auth status`, then `auth login --renew`, then `auth status` | `session.endsAt` moved to about 24 hours after the renewal | None | |
| S3 | Each read command that `read help-json` marks `needsElevatedToken`, just after a sign-in | Each one answers with data | None | |
| S4 | The workbook that took very long to convert, with `read convert-local-file-to-markdown --path <file>` | It ends in seconds | None | |
| S5 | The other real file of an old fault, with the command that failed on it | The fault does not come back | None | |
| S6 | Build the program in `auth/`: `bun build --compile --external playwright src/main.ts --outfile <folder>/ask-marcel-office-auth`. In `<folder>`, install the version of Playwright that `bun.lock` gives. Then run the program there with `login --renew`: a plain `login` can end without a browser | The browser opens, and `auth status` shows the tokens | Each run of auth writes its own path to `~/.ask-marcel/token-helper.json`. Run `auth status` with the installed program, so that the file points to it again | |

## After the last proof

1. Search Outlook, To Do, Planner and OneDrive for `QA-PROOF`, and delete what is left.
2. Add one row to the run log of [QA-PLAYBOOK.md](QA-PLAYBOOK.md), with counts only.
3. A proof that fails is a finding of the QA report. Run it again after its
   correction.
