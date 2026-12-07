# Lessons (committed)

Append-only institutional memory for this codebase, except for the atelier compaction pass, which moves retired entries to `.claude/lessons.archive.md` with their reason. See the atelier skill's `references/lessons.md` for the format and rules.

Each entry is one of `[mistake]`, `[decision]`, or `[gotcha]`. Newest first.

---

## [gotcha] 2026-12-01 | `--help` given to `parseAsync` in a test can end the test process

A test of the `config` command gave `config --help` to `parseAsync` of the write program. The `bun test` process ended at that line with no failure in its output, and the tests after it did not run. The cause was not found: the CLI shell sets `exitOverride`, so the usual `process.exit` of commander does not explain it.
Rule for next time: in a test, read the help with the `help` command of the program (`run('help')`), not with `--help`. If a run shows fewer tests than the file has, look first for a `--help` or a `--version` argument.

## [gotcha] 2026-12-01 | the bin-placeholder guard reads a template variable named `bin` as the placeholder `{bin}`

`bin-placeholders-write.test.ts` looks in the source of the package for `{bin}` before a word. The text `${bin} config` in a template literal has the same characters, so the guard reported `config` as a command that `{bin}` cannot name.
Rule for next time: do not name a variable `bin` in the source of a package. Use `binName`, as `SwitchDeps` does.

## [gotcha] 2026-12-01 | a test that kills mutants asserts each text, uses `toStrictEqual`, and asserts `error.type` and `source`

Stryker empties each text of a meta or a lifecycle entry: the `config` entry of `write-lifecycle-entries.ts` gave 23 of 41 survivors (score 86.82). Assert each text through `buildManifest` and `renderSingleCommand`, and compare a meta with `toStrictEqual`, because `argumentHint: undefined` passes `toEqual`. The runner hides the `type` of a refusal, so assert `source: 'validation'` with the code. Never guard an assertion on `result.error.type`: write `expect(result.ok).toBe(false); if (result.ok) return;` and then assert the type.
Merges: 2026-05-29 (gotcha, assert `error.type`), 2026-11-20 (gotcha, `toStrictEqual`), 2026-12-01 (gotcha, lifecycle texts).

## [mistake] 2026-11-19 | `gh pr merge --delete-branch` removed the local worktree of the branch

The landing of a pull request with `gh pr merge --rebase --delete-branch` also tried to remove the local worktree that had the branch checked out. Git removed its registration and a part of its files, and the folder stayed with leftovers. No commit was lost, because all of them were on `main`.
Rule for next time: land with `gh pr merge <n> --rebase` and no `--delete-branch`, then `git fetch origin --prune`. Remove a worktree only with its own command, after its owner is done.

## [gotcha] 2026-11-17 | Bun leaves the old shim files of a global package when its bins change

After the global install of the facade 3.0.0, the bin folder of Bun still held the `.exe` and `.bunx` shim files of the removed `ask-marcel-office` bin. The old name still started, and failed, because its target was gone.
Rule for next time: when a release removes or renames a bin, tell the user to delete the old shim files from the bin folder of Bun, and check `which <old bin>` after the install.

## [gotcha] 2026-11-17 | a local mutation run can mislead: Windows gives 0 %, and the scope, the suite and the sandbox matter

On Windows, `bun run mutate:changed` gives 0 % because the tests do not run. Read the score from CI, or apply each CI survivor by hand as a text replacement and expect a failure. `BASE` defaults to `origin/main`, so unpushed commits widen the scope: use `BASE=HEAD`. The dry run needs a 100 % green suite, and a survivor against a test file that changed during the run is stale. `bunx stryker run --mutate <path>` mutates one file.
Merges: 2026-07-16 (gotcha, `mutate:changed` scope), 2026-11-17 (gotcha, Stryker on Windows).

## [decision] 2026-11-17 | one name for each flag, and the MCP `params` take the flag form or the camelCase key

The 2026-07-24 decision removed all 77 flag aliases and all 4 `commandAliases`. `withUnknownParamRejection` (`reject-unknown-params.ts`) refuses an undeclared key with `unknown_parameter` at registry assembly, because Zod removes unknown keys silently. The MCP shell maps `message-id` and `--message-id` to `messageId` (`param-keys.ts`), because the docs and the errors show the flag form. Two forms of one key give `duplicate_parameter`. Add an alias only when each related command uses that name for the same concept.
Merges: 2026-07-24 (decision, one name for each flag), 2026-11-17 (decision, MCP `params`).

## [gotcha] 2026-11-17 | a path from inside a zip or a document goes into a file name, and `\` is a separator on Windows

`--output-dir` makes the file name of an image from the path of the image, and for a zip result also from the path of the archive entry. `withDestinations` replaced only `/`, so an entry named `..\..\x.docx` put its image outside the directory on Windows. The media pattern of the OOXML extractor (`[^/]+`) permits `\` in a part name too, so the `extract-*-images` commands had the same gap. The review of pull request 31 found it, not a test, and `media-items.ts` now replaces `/` and `\`.
Rule for next time: when a name from inside a file becomes a part of a path on disk, replace the two separators, and write the test with a `..\` name. A test that uses only `/` paths passes on all platforms and proves nothing for Windows.

## [gotcha] 2026-10-25 | `parseArgs` keeps only the last value of a repeated plain option and gives no error

Commit 22 made `gen-docs.ts` and `check-doc-numbers.ts` take one package per run. With `--package` as a plain string option, `node:util` `parseArgs` silently keeps the last of two `--package` values, so a run with two packages documents the second one only. The option keeps `multiple: true`, and the scripts refuse a second value with exit 2.
Rule for next time: when a script takes an option once, declare it `multiple: true` and refuse more than one value. Do not trust `parseArgs` to refuse a repeated option.

## [gotcha] 2026-10-18 | in a root container (a cloud session), seven chmod tests fail and Stryker cannot start: measure through a scratchpad config, or run as `nobody` on a copy

A cloud session runs `bun test` as uid 0, and root ignores the `chmod` modes that seven tests in `src/infra/filesystem-bun.test.ts` and `filesystem-node.test.ts` use to expect `io_failed`, so they fail on an untouched tree while CI (an ordinary user) stays green, and the Stryker dry run, which needs a green suite, stops `mutate:changed` and `mutate:staged`. On 2026-10-04 a scratchpad copy of `stryker.conf.json` whose command ran `bun test $(find ./src -name "*.test.ts" ! -name filesystem-bun.test.ts ! -name filesystem-node.test.ts)` measured `docs.ts` at 126 of 126 killed, and CI passed on the same commit: a left-out test can only let a mutant survive, so such a score is a lower bound. For the full suite, run as `nobody` on a copy of the tree that `nobody` owns: copy the `bun` binary out of `/root/.bun/bin` to a readable directory, make `bunx` a symlink to that copy, and put `/opt/node22/bin` on PATH, because Stryker starts Node children. The proxy CA bundle is in `/root/.ccr/`, which `nobody` cannot read, so bun warns on stderr for each network run, and `scripts/check-packed-package.ts`, which then joined the stdout and stderr of `bun pm pack`, took the warning as the tarball path, until a copy at `/opt/nbbun/ca-bundle.crt` in `NODE_EXTRA_CA_CERTS`, `SSL_CERT_FILE` and `CURL_CA_BUNDLE` made the run clean.
Rule for next time: when `id -u` prints 0, count the failures before you trust a gate, and if only the seven filesystem `io_failed` tests fail, read them as the environment and measure through a scratchpad config, never by an edit of the tests or of the shared `stryker.conf.json`. A script that reads a result from a child reads stdout only and gives stderr to the person.
Merges: 2026-10-04 (gotcha, mutate:changed as root), 2026-10-04 (gotcha, seven chmod tests), 2026-10-10 (gotcha, nobody), 2026-10-18 (gotcha, CA bundle).

## [decision] 2026-10-18 | a hint names only a flag, a tool or a server that exists for that caller

A size hint once called `--output-path` a universal remedy, but plain-JSON commands refuse it. `buildSizeHint` (`render-to-string.ts`) now reads the meta and the surface, and on MCP it names the `outputPath` param. The MCP SDK answers a call of an unregistered tool by itself (`-32602`), before the server code runs. So a pointer to another server goes in the answers of tools that exist, such as `get-command-docs` and `run-command`.
Merges: 2026-07-23 (decision, guidance strings), 2026-10-18 (gotcha, MCP SDK and an unregistered tool).

## [gotcha] 2026-10-18 | before the first commit of a session, check `core.hooksPath` and gitleaks, because the hook fails open

Git runs `.githooks/pre-commit` only when the local `core.hooksPath` points at it, so a new clone commits with no gate and no message. This cost three times (2026-06-16, 2026-07-17, 2026-10-01). The hook also skips the secret scan when `gitleaks` is not on PATH, and CI then found a token-shaped fixture (`a296c26`). Run `git config --get core.hooksPath` and `command -v gitleaks`, and report a pass only from the `pre-commit: fast gates passed.` line.
Merges: 2026-10-02 (gotcha, `core.hooksPath`), 2026-10-18 (gotcha, gitleaks not on PATH).

## [decision] 2026-10-15 | the lint options live in eslint.base.js: format with `bunx eslint --fix`, and change rule severity there, never inline

There is no `.prettierrc`: the formatting options (single quotes, 180 columns, lf, es5 trailing commas) are arguments of the `prettier/prettier` rule, which since package-split phase 2 live in `eslint.base.js` (`baseConfig(tsconfigRootDir)`), spread by the root `eslint.config.js` and by the `eslint.config.js` of each folder (`core/`, `auth/`, `read/`, `write/`). A bare `bunx prettier --write` finds no config, uses the prettier defaults (double quotes, 80 columns) and rewrites every line, as it did on 2026-10-02 to `src/infra/auth.ts` and `src/infra/auth-browser.ts` (restored from copies taken just before). `^`-ranged toolchain drift can break `bun run lint` on an unchanged HEAD: `typescript-eslint` 8.59 (inside `^8.33.1`) began to flag `_graph` / `_params` on the redirect `execute` of local-only commands, because `@typescript-eslint/no-unused-vars` has NO default `argsIgnorePattern`, and the fix is project-level, `'@typescript-eslint/no-unused-vars': ['error', { argsIgnorePattern: '^_' }]` in `eslint.base.js`, because atelier rule 15 forbids an inline `// eslint-disable`. The same drift (eslint-plugin-prettier 5.5) gave ~29 prettier/prettier warnings, auto-fixable with `bunx eslint --fix` and landed as a style-only task, not inside a feature commit. Rejected: a copy of the rules in each folder (copies drift, and `lint:strict` would mean a different thing per folder).
Rule for next time: format with `bunx eslint --fix <files>`, check with `bun run lint`, never call prettier directly, and copy a file aside before any bulk rewrite. When lint fails on a file that nobody touched, suspect a `^`-range devDependency bump and fix it at the rule or config level: a rule for every folder goes in `eslint.base.js`, a rule for one folder in the `eslint.config.js` of that folder.
Merges: 2026-06-13 (gotcha), 2026-10-03 (gotcha), 2026-10-15 (decision).

## [gotcha] 2026-10-15 | A mass text change in commits the size gate permits needs checks that accept both forms until the last commit

Package-split step 14 put placeholders such as `{bin}` and `{auth-bin}` in about 436 command references, far above the limit of 10 files and 300 lines, so the change went in 23 batches, and between them part of the source had the old literal `ask-marcel-office` and part had the placeholder. Two checks read that text, the phantom-command guard in `meta.test.ts` and `hasActionableAdvice` in `error-hints.ts`, and a check that accepts one form only fails either the first or the later batches. So both checks accepted the two forms for a short time, and the last commit (`8ef306c`) removed the old form and added a guard that refuses a literal command reference.
Rule for next time: before you divide a mass text change into batches, find each check that reads that text. Let each check accept both forms in the first commit, and remove the old form in the last commit. Do not use `--no-verify` to land the change in one commit.

## [mistake] 2026-10-04 | a stale `origin/*` ref is no statement about the remote: ask the remote before you call a push scope

On 2026-08-27 `scripts/mutate-changed.sh` (default `BASE=origin/main`) listed `get-user.ts`, `update-mail-draft.ts`, `create-reply-draft.ts` and others beside the two files under change, which read as several unpushed commits, but after a `git fetch origin`, `origin/main..HEAD` held exactly one commit (0 behind, 1 ahead), and `git status --short --branch` printed no ahead/behind bracket, so it confirmed the wrong reading. On 2026-10-04 the remote-tracking ref of the session branch sat at the start commit, so a push was offered as a fast-forward that published nothing new, and `git merge-base --is-ancestor origin/<branch> HEAD` agreed, but the `git fetch origin <branch>` just before had failed with "couldn't find remote ref", the fetch was not chained to the push with `&&`, and the push printed `* [new branch]`. No content leaked (the commit was already on main), but a trunk-only repo gained a branch on a claim checked only against a local ref. `mutate-changed.sh` now fetches the base before it diffs (`MUTATE_NO_FETCH=1` skips that).
Rule for next time: before you treat `origin/*`-relative output as a fact about the remote, run `git fetch`, and confirm push scope with `git log --oneline origin/main..HEAD` after it. Before you call a push a fast-forward, ask the remote (`git ls-remote --heads origin <branch>` printing nothing means that the push creates the branch), chain the fetch and the push with `&&`, and report a `[new branch]` line as the fact it is.
Merges: 2026-08-27 (gotcha), 2026-10-04 (mistake).

## [mistake] 2026-09-28 | a value from a live probe or a real dump in a test fixture put real directory ids in a public repo

On 2026-08-27 the identity test in `pptx-comments.test.ts` copied `S::<UPN>::<Entra object id>` triples from a diagnostic dump of a real deck with only the emails swapped for `contoso.com`, so two real Entra object ids (`5c1a3800-...`, `b83acc04-...`) shipped in `e61f1e0`, and on 2026-09-19 the chat commits took the object id of the signed-in user from a live substrate probe as the `OID` fixture of three chat tests, public for nine days. Every gate passed both times, because gitleaks does not flag a bare GUID and no test asserts on one, and they were found only by a later visit to the fixture and by a reviewer who saw a GUID unlike the patterned placeholders (confirmed against `get-current-user` in the shell with neither id printed). Recovery without `rebase -i`: `git stash`, synthesize the ids, `git reset --soft HEAD~1`, `git commit --amend`, `git push --force-with-lease` (2026-08-27), and a targeted history rewrite of every commit since, force-pushed (2026-09-28), while old commits stay fetchable by SHA on the host until its GC, and npm never had them (tests are outside the `files` of the package). A replacement of only the recognisable half of a composite identifier reads as sanitised on review while the other half travels untouched.
Rule for next time: never derive test data from a live response or a dump of real content, whatever its shape: learn the format, write it down, and build the fixture from the placeholder vocabulary (`aaaaaaaa-1111-2222-3333-444444444444`, Contoso, Robin Chen) before the first commit, with each segment of a composite identifier (`S::a::b`, connection strings, URLs with ids) treated as real until replaced. Before you commit, grep the staged diff for literals from a live probe, and compare any random-looking GUID with the ids of the user (QA playbook, ground rule 9).
Merges: 2026-08-27 (mistake), 2026-09-28 (mistake).

## [decision] 2026-09-26 | Diffs are two commands split by token tier, on jsdiff, capped at 1,000 edits

`diff-drive-items` (two files, basic token) and `diff-drive-item-versions` (a version against the live file, elevated token) share one render-and-diff core, but not one command: `needsElevatedToken` is per command, so a single command with optional `--other-*` flags would have demanded the elevated token to compare two current files. The line diff is jsdiff (`diff`, BSD-3-Clause, no dependencies of its own) rather than a hand-rolled Myers: its `maxEditLength` stops a diff of two unrelated documents early. The cap is 1,000 edits, not 5,000: jsdiff took about six seconds to give up on two unrelated 3,000-line renders at 5,000, and a document that changed in more than 1,000 lines is better read whole. Rejected alongside: immutable Outlook ids (`Prefer: IdType="ImmutableId"`) for the message that vanished between listing and read; they would change every mail command's ids for one sighting, so the not-found hint names the thread route instead.
Rule for next time: when a feature needs a secondary token on one path only, split the command along that line; and bound any quadratic library call by time on a pathological input before choosing its limit.

## [decision] 2026-09-04 | answer a stubborn mutant with a change to the production code, or accept it when the types make it unreachable

In `read-mail-attachment.ts` a value that no caller read kept 14 survivors, and its deletion moved the file from 75.93 to 88.06. If a mutation cannot change an output that a caller sees, delete the value, and do not add tests. Stryker makes one mutant per operand, and an operand that the types make unreachable is equivalent. Find its id in `reports/mutation/mutation.json`, then run `__STRYKER_ACTIVE_MUTANT__=<id> bun test` in the sandbox. A negative assertion passes on a refused input, so assert first that the call succeeded.
Merges: 2026-05-30 (gotcha, operand mutant), 2026-09-04 (decision, equivalent mutants).

## [gotcha] 2026-08-31 | measure the success path of a slow action against its timeout before you blame the service

The elevated re-capture polled for 20 s, but a capture that succeeds took 41 s to 104 s. Its fallback `clearCookies()` deleted ESTSAUTHPERSISTENT, and two entries blamed the tenant for it. With no MFA, the MCP `login` tool took 37 s to 64 s against the 60 s SDK default (`McpError -32001`), so the docs set `MCP_TOOL_TIMEOUT=300000`. Before you blame a service, check whether our own code destroyed the state, and measure a slow path once as it succeeds.
Merges: 2026-07-17 (gotcha, MCP `login` timeout), 2026-08-31 (gotcha, elevated re-capture).

## [decision] 2026-08-30 | The quote stripper stays rule-identity based; no proportion guard, and the note reports the removed share instead

The suggested fix "never strip when the result removes most of the body" fails on the real thread: the destroyed message kept 0.2% of its readable text, and real short replies above long chains kept 1.7%, 2.5%, 2.9%, 3.0%, 4.3%, 5.6% and 9.1%, so no threshold separates a swallowed body from "Thanks" above a 20 KB chain. The rule that fired separates them: `divRplyFwdMsg`, `appendonsend` and `gmail_quote` are unambiguous vendor markers, while the mobile container and the bold From-label are inferences to confirm against nearby content. Also rejected: deletion of the container rule (two messages of the corpus depend on it), and a note only when the strip looks suspicious (the caller owns that judgement). Since `82ff19f` the note gives the share of READABLE text removed, as in `quoted reply chain stripped (removed 90% of the body text)`, because by HTML length a reply that kept 9% of its visible text measures 43% intact. The share is measured from the boundary, never from the stripped output (its marker adds 66 characters), and a body that is only a marker reports 100.
Rule for next time: before you add a size or ratio guard to a heuristic, measure that ratio on the real positives AND on the real false positive. If the two ranges overlap, the guard is a coin flip, and the honest fix is to REPORT the number, not to act on it.

## [gotcha] 2026-08-30 | another writer in the same worktree (own subagents or a parallel session) can change the tree and the index while `git status` reads clean

On 2026-07-17 a 13-agent design-review workflow ran in the same worktree, and a subagent that checked "is the MCP SDK installed?" ran `bun add @modelcontextprotocol/sdk` and then `git checkout`-ed `package.json`, which also reverted the real install of the parent session, so `node_modules/@modelcontextprotocol/sdk@1.29.0` stayed, `package.json` lost the dependency and `git status` was clean. On 2026-08-30 a PARALLEL top-level session staged ITS files into this index (`.githooks/pre-commit`, a new `.github/workflows/ci.yml`, a `lint:staged` script in `package.json`, three gate scripts) and later reset the index, so the staged files of this session came back unstaged with all content on disk, and good coherent work from the other writer reads as intentional, not as interference. The recovery that worked: `git restore --staged <their files>` (it unstages with no content change), then a new staging of the paths of this session by explicit name and a new run of the gates before the commit. Also, `bun add` rewrote the `description` field and unescaped `—` to a literal em dash, a drive-by change to restore.
Rule for next time: subagents are not read-only because the question was: they run package managers and git, so after any workflow whose agents can mutate the tree, read `git status` and `git diff package.json` again, and prefer `isolation: 'worktree'` for agents that can write. Never trust an earlier `git status` in a long task: read it again before you stage and before you commit, stage by explicit path and never `git add -A`, unstage (not revert) unexpected files, and measure the size gate on the index as it is now.
Merges: 2026-07-17 (gotcha), 2026-08-30 (gotcha).

## [gotcha] 2026-08-27 | pptx comment authors outlive the comments, so "authors listed, comments empty" is a correct render far more often than a parser bug

A deck rendered 8 rows under "Comment authors" and `_(none)_` under "Comments", and the extractor was correct: `ppt/authors.xml` (modern, GUID ids) and `ppt/commentAuthors.xml` (legacy, integer ids) are append-only registries that PowerPoint never prunes when a comment is resolved or deleted. A full zip survey of 170 entries found no `ppt/comments/` folder, no comment part in `[Content_Types].xml`, no slide `_rels` to one and zero `<*:cm>` elements, and the legacy author had `lastIdx="1"`, proof that a comment had existed. The deck also had `ppt/changesInfos/`, WPS Office tags (`KSO_WM_BEAUTIFY_FLAG`) and think-cell, so a round trip outside PowerPoint that dropped the p188 parts is the likely history. Both registries carry the directory identity of the commenter in `userId` as `S::<UPN>::<Entra object id>`, directly on the modern `<author>` and on the legacy `<cmAuthor>` only inside a `<p15:presenceInfo>` under `extLst > ext`, and that is now the `email` column.
Rule for next time: before you touch the comment extractor, list the zip entries. An author in the registry proves that someone commented once, never that a comment is still in the file: diagnose from `ppt/comments/` plus a grep for `<*:cm>` across every part, and report "the file has no comments".

## [gotcha] 2026-07-23 | Graph reads a SATISFIED `$top` on mail delta as "sync complete" and hands back a deltaToken; the honoured-OData set differs per delta endpoint and must be probed, not assumed

`list-mail-folder-messages-delta --top 2` on a 67-message Inbox returned 2 messages and an `@odata.deltaLink`, so the caller banked a delta token for a sync that never happened. Each delta endpoint and each child collection honours a different set of OData options, and Graph ignores some of them with no error. The `meta` of each command gives its probe result (`list-mail-folder-messages-delta`, `get-drive-delta`, `get-drive-root-delta`, `list-mail-folders-delta`, `list-group-thread-posts`), and a command refuses a flag that Graph ignores instead of a silent removal.
Rule for next time: before you expose an OData passthrough on a delta endpoint or a child collection, probe THAT endpoint to completion, on a collection of two items or more, with a predicate that matches nothing (honoured gives 0 items, ignored gives the full page), an offset (compare the id of the first item) and a page bound (`nextLink` means a real page size, a `deltaLink` on the first page means that the flag ended the sync). A flag that Graph ignores is worse than a missing flag, because the response looks obedient.

## [mistake] 2026-07-16 | a fake mirrors your assumption of the API: assert the negative with a throwing fake, and run the command live

On 2026-06-23 a fixture used `chatType: 'oneOnOne'`, but the substrate says `'chat'`. On 2026-07-13 a PATCH replaced the body of a forward (`3e78efb`), and a cache probe made `login --force` a no-op. On 2026-07-16 a regex edit for `--tenant-id` missed `graph.get`, and each suite was green. Assert the negative with a fake that throws (`tenant-routing.test.ts`), and test internal control flow at the seam of the adapter. Run a command live before you call it done when it depends on a Graph or substrate answer.
Merges: 2026-07-13 (mistake, green fakes), 2026-07-13 (mistake, `login --force`), 2026-07-16 (mistake, `graph.get`).

## [mistake] 2026-07-15 | The basic-token refresh OVERWROTE the cache instead of merging, silently wiping the elevated / chatsvcagg / ic3 tokens on every renewal

`refreshToken` (auth.ts) wrote a fresh `{ access_token, expires_on, refresh_token }` to the cache, so each silent basic-token refresh dropped the three secondary tokens, while every other write path (`setElevated` / `setChatsvcagg` / `setIc3`, the substrate RT rotation) merged with `{ ...existing, ... }`. The user saw it: `scopes-check` showed elevated/chatsvcagg/ic3 `available:false, scopes:[]` and the cache held only the three basic keys shortly after a `login --force` that had captured all four, and elevated hurt most, because it has no refresh_token and could return only through a forced browser login. The fix spreads `...cached` FIRST in the write object of refreshToken. The old "refreshes expired token" test asserted only `result.ok`, and the new guard seeds a four-token cache with the basic token expired, calls `getAccessToken()`, reads the cache back and asserts that the secondaries and the rotated refresh_token survive.
Rule for next time: make EVERY cache or state write MERGE (`{ ...existing, <changed fields> }`), never build a fresh record from a subset of fields. When a function mutates and then returns, a test of the RETURN value proves nothing about the disk, so add one that asserts the PERSISTED side effect.

## [mistake] 2026-06-02 | `/tmp/...${Date.now()}.json` temp paths collide across parallel `bun test` processes → flaky

`build-deps.test.ts` seeded a real cache at `/tmp/atelier-build-deps-cache-${Date.now()}.json` and deleted it in `finally`, but `Date.now()` (ms) is NOT unique across processes, so overlapping `bun test` runs (CI shards, a `bun run` against a background mutation run, or the spawned dry run of Stryker) can share the path, and one cleanup deletes the file that another reads. It failed only under load (0/6 idle runs, 1/4 parallel runs) and BLOCKED Stryker, whose first dry run must be 100% green. The fix is `mkdtempSync(join(tmpdir(), 'prefix-'))` for a directory that the OS makes unique (node:fs is allowed in tests per hard rule 20, and three infra tests already do this), a write inside it, and `rmSync(dir, {recursive:true})` in `finally`. To find a load-sensitive flake, run N suites in parallel, not N in sequence.
Applies to: every test that touches a real temp path. Never key a shared-filesystem path on `Date.now()` alone.

## [gotcha] 2026-05-29 | an uncovered unit at 99 %: find it in lcov, then change the source, not the tests

When the text coverage report shows 99.x % with an empty `Uncovered Line #s` cell, set `coverageReporter` to `["lcov"]` and grep `coverage/lcov.info` for `DA:N,0`. A `.toSorted((a,b) => …)` over one element never calls its comparator, which is then an uncovered function. Do not add tests for an impossible branch: change the source so that the uncovered unit does not exist.
Merges: 2026-05-06 (gotcha, lcov), 2026-05-29 (gotcha, `.toSorted`).
