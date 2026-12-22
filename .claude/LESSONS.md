# Lessons (committed)

Append-only institutional memory for this codebase, except for the atelier compaction pass, which moves retired entries to `.claude/lessons.archive.md` with their reason. See the atelier skill's `references/lessons.md` for the format and rules.

Each entry is one of `[mistake]`, `[decision]`, or `[gotcha]`. Newest first.

---

## [decision] 2026-12-22 | the packages have no MCP server, and the gate of the write commands stays

ADR 0007 supersedes ADR 0001: the `mcp` argument, the three servers, their gateway and the SDK go before the first publish of 1.0.0. The switches of the write commands stay in the CLI and in the library, with their tests. It is only about the server of these packages: a plugin of the skill can still use a connector of the agent harness.
Rule for next time: write a hint, a refusal or a description for the CLI and the library only, and add no text for an MCP caller.

## [gotcha] 2026-12-01 | `--help` given to `parseAsync` in a test can end the test process

A test gave `config --help` to `parseAsync` of the write program, and the `bun test` process stopped there with no failure. The 2026-07-17 review found that commander `_exit` calls `process.exit` when `exitOverride` does not throw.
Rule for next time: in a test, read the help with `run('help')`. When a run shows fewer tests than the file has, look for a `--help` or `--version` argument.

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

`--output-dir` makes an image file name from paths inside a zip or a document. `withDestinations` replaced only `/`, so an entry named `..\..\x.docx` wrote outside the directory on Windows, and `media-items.ts` now replaces `/` and `\`. A review found it, not a test.
Rule for next time: replace both separators in a name from inside a file, and write the test with a `..\` name.

## [gotcha] 2026-10-25 | `parseArgs` keeps only the last value of a repeated plain option and gives no error

With `--package` as a plain string option, `node:util` `parseArgs` silently keeps the last of two values. `gen-docs.ts` and `check-doc-numbers.ts` now declare `multiple: true` and refuse a second value with exit 2.
Rule for next time: when a script takes an option once, declare it `multiple: true` and refuse more than one value.

## [gotcha] 2026-10-18 | in a root container (a cloud session), seven chmod tests fail and Stryker cannot start

In a cloud session the tests run as uid 0, so seven `io_failed` tests in `core/src/infra/filesystem-bun.test.ts` and `filesystem-node.test.ts` fail, and the Stryker dry run stops. Measure through a scratchpad copy of `stryker.conf.json` that leaves out the two files, and read the score as a lower bound. For the full suite, run as `nobody` on a copy of the tree, with a copy of `bun` and `/opt/node22/bin` on PATH. Give `nobody` a copy of the CA bundle of `/root/.ccr/` in `NODE_EXTRA_CA_CERTS`.
Rule for next time: when `id -u` prints 0, count the failures, and never edit the tests or the shared `stryker.conf.json` for this.

## [decision] 2026-10-18 | a hint names only a flag, a tool or a server that exists for that caller

A size hint once called `--output-path` a universal remedy, but plain-JSON commands refuse it. `buildSizeHint` (`render-to-string.ts`) now reads the meta and the surface, and on MCP it names the `outputPath` param. The MCP SDK answers a call of an unregistered tool by itself (`-32602`), before the server code runs. So a pointer to another server goes in the answers of tools that exist, such as `get-command-docs` and `run-command`.
Merges: 2026-07-23 (decision, guidance strings), 2026-10-18 (gotcha, MCP SDK and an unregistered tool).

## [gotcha] 2026-10-18 | before the first commit of a session, check `core.hooksPath` and gitleaks, because the hook fails open

Git runs `.githooks/pre-commit` only when the local `core.hooksPath` points at it, so a new clone commits with no gate and no message. This cost three times (2026-06-16, 2026-07-17, 2026-10-01). The hook also skips the secret scan when `gitleaks` is not on PATH, and CI then found a token-shaped fixture (`a296c26`). Run `git config --get core.hooksPath` and `command -v gitleaks`, and report a pass only from the `pre-commit: fast gates passed.` line.
Merges: 2026-10-02 (gotcha, `core.hooksPath`), 2026-10-18 (gotcha, gitleaks not on PATH).

## [decision] 2026-10-15 | format with `bunx eslint --fix`, never with prettier, and fix lint drift in `eslint.base.js`

There is no `.prettierrc`: the format options are arguments of `prettier/prettier` in `eslint.base.js`, which each folder spreads through `baseConfig(tsconfigRootDir)`. A bare `bunx prettier --write` uses the defaults (double quotes, 80 columns) and rewrites every line. A `^` range bump (`typescript-eslint` 8.59, eslint-plugin-prettier 5.5) can break `bun run lint` on an unchanged HEAD: fix it in `eslint.base.js`, in a style-only commit.
Rule for next time: format with `bunx eslint --fix <files>`, and copy a file aside before a bulk rewrite.

## [gotcha] 2026-10-15 | a mass text change in commits that the size gate permits needs checks that accept both forms until the last commit

Package-split step 14 changed about 436 command references to `{bin}` placeholders in 23 batches, so the source had both forms between commits. The guard in `meta.test.ts` and `hasActionableAdvice` in `error-hints.ts` read that text, so both accepted the two forms until the last commit (`8ef306c`).
Rule for next time: before you divide a mass text change, let each check that reads the text accept both forms. Remove the old form in the last commit, and do not use `--no-verify`.

## [mistake] 2026-10-04 | a stale `origin/*` ref is no statement about the remote: ask the remote before you call a push scope

On 2026-10-04 a stale remote-tracking ref made a push look like a fast-forward, but the `git fetch` before it failed. The push printed `* [new branch]` on a trunk-only repo. `scripts/mutate-changed.sh` now fetches its base (`MUTATE_NO_FETCH=1` skips that).
Rule for next time: run `git fetch` before you treat `origin/*` output as a fact. Before a push, run `git ls-remote --heads origin <branch>` (no output means a new branch), chain the fetch and the push with `&&`, and report a `[new branch]` line.

## [mistake] 2026-09-28 | a value from a live probe or a real dump in a test fixture put real directory ids in a public repo

On 2026-08-27 a pptx test copied `S::<UPN>::<Entra object id>` triples from a real deck and changed only the emails (`e61f1e0`). On 2026-09-19 three chat tests took the object id of the user from a live probe. Every gate passed, because gitleaks does not flag a bare GUID, and the fix needed a history rewrite.
Rule for next time: never build test data from a live answer or a real dump. Use placeholders such as `aaaaaaaa-1111-2222-3333-444444444444`, treat each segment of a composite id as real, and apply ground rule 9 of `docs/QA-PLAYBOOK.md`.

## [decision] 2026-09-26 | diffs are two commands split by token tier, on jsdiff, capped at 1,000 edits

`diff-drive-items` (basic token) and `diff-drive-item-versions` (elevated token) are two commands, because `needsElevatedToken` is per command. jsdiff stops at a `maxEditLength` of 1,000: at 5,000 it took about six seconds on two unrelated 3,000-line renders.
Rule for next time: when only one path needs a secondary token, split the command along that line. Bound a quadratic library call on a bad input by time before you choose its limit.

## [decision] 2026-09-04 | answer a stubborn mutant with a change to the production code, or accept it when the types make it unreachable

In `read-mail-attachment.ts` a value that no caller read kept 14 survivors, and its deletion moved the file from 75.93 to 88.06. If a mutation cannot change an output that a caller sees, delete the value, and do not add tests. Stryker makes one mutant per operand, and an operand that the types make unreachable is equivalent. Find its id in `reports/mutation/mutation.json`, then run `__STRYKER_ACTIVE_MUTANT__=<id> bun test` in the sandbox. A negative assertion passes on a refused input, so assert first that the call succeeded.
Merges: 2026-05-30 (gotcha, operand mutant), 2026-09-04 (decision, equivalent mutants).

## [gotcha] 2026-08-31 | measure the success path of a slow action against its timeout before you blame the service

The elevated re-capture polled for 20 s, but a capture that succeeds took 41 s to 104 s. Its fallback `clearCookies()` deleted ESTSAUTHPERSISTENT, and two entries blamed the tenant for it. With no MFA, the MCP `login` tool took 37 s to 64 s against the 60 s SDK default (`McpError -32001`), so the docs set `MCP_TOOL_TIMEOUT=300000`. Before you blame a service, check whether our own code destroyed the state, and measure a slow path once as it succeeds.
Merges: 2026-07-17 (gotcha, MCP `login` timeout), 2026-08-31 (gotcha, elevated re-capture).

## [decision] 2026-08-30 | the quote stripper decides by the rule that fired, with no ratio guard, and the note reports the removed share

No ratio guard works: a destroyed body kept 0.2 % of its readable text, and real short replies kept 1.7 % to 9.1 %. The rule that fired separates them, so vendor markers cut and inferred markers need a confirmation. The note reports the removed share (`removed 90% of the body text`) since `82ff19f`.
Rule for next time: measure a ratio guard on the real positives and the real false positive. If the ranges overlap, report the number and do not act on it.

## [gotcha] 2026-08-30 | another writer in the same worktree (a subagent or a parallel session) can change the tree and the index while `git status` reads clean

A review subagent ran `bun add` and `git checkout package.json`, which reverted an install of the parent session (2026-07-17). A parallel session staged its files into this index, then reset it (2026-08-30). Recover with `git restore --staged <their files>`, then stage the paths of this session by name and run the gates again.
Rule for next time: read `git status` and `git diff package.json` again after agents that can write, and use `isolation: 'worktree'` for them. Stage by explicit path, never `git add -A`.

## [gotcha] 2026-08-27 | pptx comment authors outlive the comments, so "authors listed, comments empty" is usually a correct render

`ppt/authors.xml` and `ppt/commentAuthors.xml` keep each author after the comments go. A deck with 8 authors had no `ppt/comments/` folder and zero `<*:cm>` elements, so the empty render was correct.
Rule for next time: list the zip entries and grep for `<*:cm>` before you change the comment extractor, and report "the file has no comments".

## [gotcha] 2026-07-23 | Graph reads a satisfied `$top` on mail delta as "sync complete", and each delta endpoint accepts its own OData set

`list-mail-folder-messages-delta --top 2` on a 67-message Inbox returned 2 messages and an `@odata.deltaLink`, so the caller kept a token for a sync that never happened. Graph ignores some OData options of each delta endpoint with no error.
Rule for next time: before you expose an OData passthrough on a delta endpoint, probe it on 2 items or more. Use a predicate that matches nothing, an offset and a page bound, and refuse each flag that Graph ignores.

## [mistake] 2026-07-16 | a fake mirrors your assumption of the API: assert the negative with a throwing fake, and run the command live

On 2026-06-23 a fixture used `chatType: 'oneOnOne'`, but the substrate says `'chat'`. On 2026-07-13 a PATCH replaced the body of a forward (`3e78efb`), and a cache probe made `login --force` a no-op. On 2026-07-16 a regex edit for `--tenant-id` missed `graph.get`, and each suite was green. Assert the negative with a fake that throws (`tenant-routing.test.ts`), and test internal control flow at the seam of the adapter. Run a command live before you call it done when it depends on a Graph or substrate answer.
Merges: 2026-07-13 (mistake, green fakes), 2026-07-13 (mistake, `login --force`), 2026-07-16 (mistake, `graph.get`).

## [mistake] 2026-07-15 | the basic-token refresh overwrote the cache instead of a merge, and removed the elevated, chatsvcagg and ic3 tokens

`refreshToken` in `auth/src/infra/auth.ts` wrote a new `{ access_token, expires_on, refresh_token }` record, so each silent refresh removed the three secondary tokens. The old test asserted only `result.ok`, and the new test reads the cache back.
Rule for next time: make each cache or state write a merge (`{ ...existing, <changed fields> }`), and assert the persisted result, not only the return value.

## [mistake] 2026-06-02 | a temp path keyed on `Date.now()` collides across parallel `bun test` processes

`/tmp/...${Date.now()}.json` is not unique across parallel `bun test` processes, so one cleanup deleted the file of another run (1 failure in 4 parallel runs) and blocked Stryker. Use `mkdtempSync(join(tmpdir(), 'prefix-'))` and `rmSync(dir, {recursive:true})` in `finally`.
Rule for next time: to find a load-sensitive flake, run N suites in parallel, not in sequence.

## [gotcha] 2026-05-29 | an uncovered unit at 99 %: find it in lcov, then change the source, not the tests

When the text coverage report shows 99.x % with an empty `Uncovered Line #s` cell, set `coverageReporter` to `["lcov"]` and grep `coverage/lcov.info` for `DA:N,0`. A `.toSorted((a,b) => …)` over one element never calls its comparator, which is then an uncovered function. Do not add tests for an impossible branch: change the source so that the uncovered unit does not exist.
Merges: 2026-05-06 (gotcha, lcov), 2026-05-29 (gotcha, `.toSorted`).
