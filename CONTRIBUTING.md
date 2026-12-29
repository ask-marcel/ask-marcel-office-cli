# Contributing

This guide is for a person who changes the code of this repository. To use the
packages, read the README of each package:
[auth](auth/README.md), [read](read/README.md) and [write](write/README.md).

## The workspace

The repository is one Bun workspace with five folders. The root holds no
package and no `src/`. It keeps the shared configs, `scripts/` and the docs.

| Folder | npm name | Published | What it holds |
|:--|:--|:--|:--|
| `core/` | `@ask-marcel/office-core` | No (private) | The shared code: the domain types, the Graph clients, the CLI and MCP shells, the presenter. Each bundle inlines it. |
| `auth/` | `@ask-marcel/office-auth` | In the facade | The sign-in, the token cache and the token helper |
| `read/` | `@ask-marcel/office-read` | In the facade | The read commands and the converters |
| `write/` | `@ask-marcel/office-write` | In the facade | The write commands: mail and calendar drafts, the state of mail, To Do, Planner and the PDF conversions |
| `cli/` | `ask-marcel-office-cli` | Yes | The facade: it holds the three packages and installs their three bins. It holds no command. |

The names `@ask-marcel/office-auth`, `-read` and `-write` are names of this
workspace only. On npm they belong to somebody else, so never publish them and
never write a text that tells a user to install them.

Each folder has its own `package.json`, configs, tests and gates, and the same
layout: `src/{domain,use-cases,infra,presenter,composition}`. The folder of a
file decides its package (`scripts/check-package-imports.ts`). The plan of the
split is [docs/plans/2026-10-01-package-split.md](docs/plans/2026-10-01-package-split.md),
and the decision is [ADR 0003](docs/adr/0003-split-into-auth-read-write-packages.md).
The decision for the facade is
[ADR 0005](docs/adr/0005-facade-package-ask-marcel-office-cli-3.md).

Clone with symbolic links on, because the atelier skills in `.claude/skills/`
are links. On Windows, turn on developer mode and clone with
`git clone -c core.symlinks=true <url>`. In a clone that you have, run
`git config core.symlinks true`, then `git checkout -- .claude/skills`.

Set up a checkout one time:

```sh
bun install
git config core.hooksPath .githooks
```

Git keeps `core.hooksPath` in the local config of the clone, not in the
repository, so a new clone has no hooks until you run the second command. A
linked worktree (`git worktree add`) shares the config of its clone. Each
`bun install` runs `scripts/check-hooks.sh`, which warns when the hooks are off
and changes nothing. `bun run check:hooks` runs the check alone (exit 1 when
the hooks are off).

In a new checkout, run the auth bin one time (`bun run src/main.ts status` in
`auth/`) before a read or write command. Only the auth bin records the token
helper in `~/.ask-marcel/token-helper.json`. Run it again when you change
between the source and `dist/`, because the file names the last one that ran.

## The commands of each folder

Run these commands in the folder that you change:

| Command | What it does | Folders |
|:--|:--|:--|
| `bun run test` | The tests of the folder, in random order (`--randomize`). A red run prints its seed; `bun test --seed=<n>` runs that order again | all |
| `bun run lint` / `bun run lint:strict` | ESLint (fast / type-aware), 0 errors and 0 warnings | all |
| `bun run typecheck` | `tsc --noEmit` | all |
| `bun run coverage` | 100% on every tier of `src/` | all |
| `bun run mutate:changed` | Stryker on the changed domain and use-case files (90% or more for each file) | all |
| `bun run mutate:sweep` | Stryker on all the domain and use-case files, 90% or more for each file. Long in `read/`: `mutation.yml` does it in shards | all |
| `bun run build` | `dist/`: the bundles with core inlined, and the declarations (in `cli/`: the three bins, no declarations) | auth, read, write, cli |
| `bun run check:packed` | Packs the package, and installs the tarball in a clean consumer. In `cli/` it installs the local bundle and runs each bin, after a build of the four folders. | auth, read, write, cli |
| `bun run docs:gen` | Makes the generated tables of `COMMANDS.md` (and, in `build`, `dist/commands.json`) | auth, read, write |
| `bun run check:docs` | Fails when `COMMANDS.md` is out of date. In read and write, it also fails when `dist/commands.json` is out of date. It also fails when a count in `README.md`, `USAGE.md` or `COMMANDS.md` does not match the registry, or when a count in `README.md` or `USAGE.md` has no claim. | auth, read, write |
| `bun run smoke` | Runs `dist/` under node and bun | auth, read, write |
| `bun run smoke:packed` | Installs the packed tarball in an empty folder and runs the smoke | read |

At the root, `bun run test` runs the tests of every folder. `bun run lint` lints
the root config files, and `bun run typecheck` checks `scripts/`.
`bun run check:read-bundle` and `bun run check:package-imports` check the
package borders.

When you change the registry of a package, run `bun run docs:gen` in its
folder and commit the new `COMMANDS.md`. Do not edit the generated tables by
hand.

## The local install of the facade

npm has the released versions. To install the code of a checkout on your
computer, build the four folders, then make the local bundle and install it:

```sh
for folder in auth read write cli; do (cd "$folder" && bun run build); done
bun scripts/facade-bundle.ts ~/.ask-marcel-office-local --global
ask-marcel-office-auth status
```

In PowerShell:

```powershell
foreach ($folder in 'auth', 'read', 'write', 'cli') { Push-Location $folder; bun run build; Pop-Location }
bun scripts/facade-bundle.ts "$HOME\.ask-marcel-office-local" --global
ask-marcel-office-auth status
```

`scripts/facade-bundle.ts` writes one tarball that holds the facade and the
three packed packages. With `--global` it runs `bun add -g` on that tarball,
which replaces an installed `ask-marcel-office-cli`. Keep the tarball: Bun
records its path. The last command makes the token helper point to the global
auth bin. The install is a copy: build and install again after a change.

### The local deploy

`bun scripts/deploy-local.ts <out-dir>` does the build, the packed check and the
tarball in one command. It also compiles the three programs and checks the
version of each one. A program reads its environment only, and no `bunfig.toml` or
`.env` of the folder where it starts. The script stops at the first step that fails, and the last line of
a good run ends with `0 failures`. The new files move to `<out-dir>` only after
the last check, so a failed build or check leaves the old ones. With `--global` it also
installs the tarball, in its last step. After that, run
`ask-marcel-office-auth status` one time: it makes the token helper point to the
global auth bin. The script does not do it, because it signs in nowhere, reads
no tenant and does not touch `~/.ask-marcel`.

Run it after a pull request that changes package source has landed: until then,
the programs on your computer are the old ones. A change of CI, hooks or docs
needs no deploy. A browser sign-in does not work from the compiled auth program
alone: it needs Playwright, which only an install has.

## How the code is built

`core/src/composition/cli-shell.ts` (commander) and
`core/src/composition/mcp-shell.ts` (MCP over stdio) both call
`core/src/composition/run-registry-command.ts`. That module does all the work
between "a command and its params" and "a value or a failure". It maps the
option names, reads the local files and sets the source of an error. It also
does `--output-path` and `--output-dir`. A fix there reaches both front ends.

These shells and the docs builders import no registry. They get the package
(its registry, its lifecycle entries, its bin and its package name) as an
argument. Each package gives its own: `read/src/composition/single-package.ts`,
`write/src/composition/write-package.ts` and
`auth/src/composition/auth-package.ts`.

`core/src/presenter/render-to-string.ts` makes the output string, and
`core/src/presenter/output.ts` is the only module that writes to stdout. The MCP
server cannot write to stdout, because stdout carries its JSON-RPC frames. Thus
it uses the string and gives it back as the tool content.

## The pre-commit hook

`.githooks/pre-commit` has five fast gates: the commit size (10 files and 300
lines at most), `package.json` (no `latest` or `*`), gitleaks, the staged lint
and the typecheck. The lint and the typecheck run in each folder with a staged
change. A change under `core/` also runs them in `auth/`, `read/` and `write/`.
A change outside the folders runs them at the root.

Install gitleaks, or the hook skips the secret scan and says so only in its
log. `.githooks/commit-msg` refuses a header that is not a Conventional Commit:
`type(scope)!: subject`, with a type from
`feat fix docs style refactor perf test build ci chore revert`, a lowercase
scope (no comma) and no period at the end, 100 characters at most.

The hook does not run the tests, the coverage, `lint:strict` or the mutation.
Run them in the folder before you commit. CI runs them all.

## CI

`.github/workflows/ci.yml` is the gate that you cannot skip. Its jobs:

| Job | What it runs |
|:--|:--|
| `gates` | The scripts and their selftests, the commit messages, the size of each commit and no merge commit in the range, the secret scan of the full history, the root lint and typecheck, the package borders, the red fixture of the command reference and the dependency audit |
| `workspace` | One job for each folder: `lint:strict`, typecheck, tests, coverage, the mutation of the changed lines (not in `read/`), and for a published folder `build`, `check:docs` and `check:packed`. Auth and write also run their bundle smoke here. The `cli` job builds the four folders and runs the packed check of the facade. |
| `mutation` | The mutation of the changed lines of `read/`, in 8 shards |
| `smoke` | The build of `read/`, its bundle smoke and its packed-install smoke |
| `windows-helper` | The token helper round trip on Windows, then the tests of `core/`, `auth/`, `read/`, `write/` and `cli/`, then the build of `auth/`, `read/`, `write/` and `cli/`, then the packed check of the facade |

`gates` fails when the `workspace` matrix misses a folder
(`scripts/check-ci-matrix.ts`). It also fails when a `uses:` of a workflow is
not pinned at a full commit SHA (`scripts/check-action-pins.ts`): a tag can
move, a SHA cannot. Write the release in a comment after the SHA
(`# v4.4.0`), and keep the same major when you raise a pin.

The mutation stops by itself after 25 minutes. The summary of the job names the
lines that did not fit, which is no failure. A changed file is red when less than
90% of what was measured is caught, and the message names each missed fault with
its line. When only a test changed, nothing is mutated: run
`bun run mutate:changed` in the folder.

`.github/workflows/mutation.yml` runs only when you start it: the mutation of
all the files, because `ci.yml` mutates only the changed lines. When it is red,
the page of the run names each file under 90% with its score. Write the missing
tests for it.

`.github/workflows/audit.yml` runs each day, and `.github/workflows/branches.yml`
runs when you start it by hand. They are not merge gates. `audit.yml` runs
`bun audit --audit-level=high` on the locked tree, and
`scripts/check-host.py`, which fails when the settings of the repository change
(see [Landing a branch](#landing-a-branch)). `branches.yml` runs
`scripts/check-branches.sh`, which fails on a branch that has landed but is
still on the remote, or on a branch that is more than one day old, and then
`check-host.py` too.

## Landing a branch

`main` stays linear (atelier hard rule 38).

1. Start a branch from a fetched `main`, and land it on the same day.
2. To keep the branch current, rebase it onto `main`. Do not merge `main`
   into it.
3. Nobody presses merge: a green pull request lands itself. When every job of
   `ci.yml` passes on a pull request, `.github/workflows/land.yml` runs
   `scripts/land-on-green.sh` from `main`. The script waits for the other
   checks on the head, then rebase-merges the pull request at the head that CI
   tested. It skips a draft and a pull request from a fork. It refuses (a red
   run of `land` under Actions) when a check did not pass, or when the branch
   is behind `main`: rebase onto `main` and push, and CI runs again. Pushing
   the branch and opening the pull request is thus the last human decision.
   To review each pull request by hand before it lands, set the repository
   variable `LAND_ON_GREEN` to `off`. Dependabot pull requests
   (`.github/dependabot.yml`) never land by themselves: `land.yml` skips a
   `dependabot/` branch, and the owner reads and merges each one by hand.
   Do not use a merge commit or a squash.
   `scripts/check-commit-range.sh` fails a pull request or a push that holds a
   merge commit, or a commit of more than 10 files or 300 lines. Thus
   `git commit --no-verify` does not get past the size limit.
4. GitHub deletes the branch when it lands. Start the next work from the new
   `main`. A merge by the land workflow starts no `push` run of `ci` on
   `main`; the pull request run, on a head that contains `main`, is the test
   of that tree.

The maintainer sets these repository settings by hand, one time.
`check-host.py` reads them each day (`audit.yml`):

- The default branch is `main`.
- Merge commits and squash merges are off, and rebase merges are on.
- "Automatically delete head branches" is on.
- A ruleset named `main` on the default branch, with no bypass, holds the
  rules of `scripts/host-ruleset.json`: restrict deletions, block force pushes,
  require linear history, require a pull request (rebase merges only) and
  require the status checks of `ci.yml` (every job of the `ci` workflow, with
  the branch up to date with `main`). Nobody pushes to `main` directly. The
  pull request needs no approving review while the repository has one
  maintainer; raise `required_approving_review_count` when a second one joins.
  A new or renamed CI job changes the names of the checks: change the file in
  the same commit. `scripts/check-required-checks.ts` (in `gates`) fails when
  the required checks and the checks of `ci.yml` differ.

## Versions and tags

The repository has one form of tag, `vX.Y.Z`, with the number of the facade
(`cli/package.json`). One tag stands for the four published folders at one
commit. `auth/`, `read/` and `write/` keep their own version and changelog, and
the notes of the GitHub release give them. A fix in one package gives a new
facade version and a new tag. Only the maintainer makes a tag or a
release. The decision is
[ADR 0007](docs/adr/0007-one-tag-for-the-repository.md).

## The docs

- Each published folder has `README.md` (for npm), `USAGE.md` and
  `COMMANDS.md`. A doc gives only the counts of its own package.
- `bun run check:docs` checks the counts of commands and entries in these
  three docs against the registry (`scripts/check-doc-numbers.ts`). Write such
  a count in digits, in an anchored sentence of a claim of that script. A new
  count sentence in `README.md` or `USAGE.md` needs a new claim in the same
  commit.
- The root `README.md` is the front page: the value, three start steps and links. Keep it
  at one or two screens. Details go in `docs/` or in the docs of a package.
- `docs/COMMANDS.md`, `docs/USAGE.md`, `docs/commands.json` and `docs/demo.gif`
  are the docs of `ask-marcel-office-cli` 2.8.0. Its npm page links them. Do
  not change them for the packages.
- [docs/QA-PLAYBOOK.md](docs/QA-PLAYBOOK.md) is the full health check of the
  command surface. Run it before a release.
- [docs/LIVE-PROOFS.md](docs/LIVE-PROOFS.md) lists the proofs that only the maintainer
  can run, on a real account. He runs them when he wants the result on record.
- [auth/TOKEN-TIERS.md](auth/TOKEN-TIERS.md) gives the probe facts of the token tiers (scopes, captures, lifetimes, guest tier). Read it before you change auth code. It is not in the npm package.
- The decisions are in [docs/adr/](docs/adr/), and the lessons are in
  `.claude/LESSONS.md`.
