#!/usr/bin/env bash
#
# Run Stryker mutation testing on files differing from `origin/main` plus any
# uncommitted edits and untracked files. Used during iteration to catch
# surviving mutants before staging.
#
# Override the base ref with the BASE env var; skip the ref refresh with
# MUTATE_NO_FETCH=1 (offline, or when BASE is deliberately stale):
#
#   BASE=HEAD~3 bun run mutate:changed
#
# `--lines` runs nothing: it prints each file of the scope with its changed lines
# (scripts/changed-lines.ts), one a line, and leaves out a file that has none, as
# the source of a test when only the test changed. ci.yml hands that list to
# scripts/mutate-lines.ts. What the script says for a person then goes to stderr.
#
# A repo with no `origin/main` yet (greenfield, before the first push) must set
# BASE to a local ref; an unknown base fails loudly rather than passing empty.
#
# Stage a move (git mv, or git add -A) before running this: to git an unstaged
# move is a new untracked file, so it is mutated in full.
#
# See skills/atelier/references/workflow.md (Mutation testing).

set -euo pipefail

lines=""
if [ "${1:-}" = "--lines" ]; then
  lines=1
  exec 3>&1 1>&2
fi

BASE="${BASE:-origin/main}"

# `origin/*` is a LOCAL cache of the remote, moved only by a fetch. Against a
# stale ref, `$BASE...HEAD` still holds commits pushed long ago: the mutation
# set widens by files nobody touched, and the same list reads as "unpushed
# work". Refresh it, but never fail the run on a network error.
if [ -z "${MUTATE_NO_FETCH:-}" ] && [ "${BASE#origin/}" != "$BASE" ]; then
  git fetch --quiet origin "${BASE#origin/}" || true
fi

# An unknown BASE makes every diff below fail. The diffs fail the run on their
# own (see below); this check names the cause before git's error does.
if ! git rev-parse --verify --quiet "$BASE^{commit}" >/dev/null; then
  echo "mutate:changed: base ref '$BASE' does not exist (fetch it, or set BASE=)" >&2
  exit 1
fi

echo "mutate:changed: base ${BASE} $(git rev-parse --short "$BASE")" \
     "($(git log -1 --format=%cr "$BASE")), HEAD +$(git rev-list --count "$BASE"..HEAD)"

# shellcheck source=scripts/mutation-scope.sh
. "$(dirname "$0")/mutation-scope.sh"

# With SHARD_INDEX and SHARD_COUNT set, only one shard of the files is
# mutated (scope_shard in mutation-scope.sh); CI runs the shards in parallel.
#
# Files that differ from BASE, plus uncommitted and staged edits, plus
# untracked files. Untracked matters: a brand-new source file appears in NO
# diff, so without it a new domain or use-case file is never mutated and the run
# still exits 0. A file whose only change is its import lines (a move) is left
# out, and paths are mapped to the folder this runs in (mutation-scope.sh).
#
# A changed test file pulls in the source it covers. Test files carry no
# mutants, so a commit touching ONLY tests used to present zero files: the gate
# printed "no files in mutation scope changed" and passed having run nothing.
# That hides the one change mutation testing exists to catch, a test WEAKENED
# against production code nobody edited, and it hid a real 89.14 behind a green
# run on 2026-08-30. Partial by construction: a shared test file with no sibling
# source (commands.test.ts covers ~180 command modules) still maps to nothing.
#
# The sources are chained with && because errexit is off inside $(...): run as
# separate lines, a failing diff (no merge base on a shallow clone, a base from
# rewritten history) left only the last command's status, and the run printed
# "no files in mutation scope changed" and exited 0 having mutated nothing.
#
# With --lines the shard comes after the lines, so no shard gets files that then
# fall out. They count from the commit where the branch began, so a line that
# only BASE changed since then is not one of ours.
with_lines() {
  if [ -z "$lines" ]; then
    cat
    return
  fi
  local since
  since=$(git merge-base "$BASE" HEAD) && bun run "$(dirname "$0")/changed-lines.ts" "$since"
}

files=$( {
  scope_changed_paths "$BASE"...HEAD &&
    scope_changed_paths HEAD &&
    scope_changed_paths --cached &&
    scope_untracked
} | scope_filter | with_lines | scope_shard)

if [ -z "$files" ]; then
  echo "mutate:changed: no files in mutation scope changed since ${BASE}"
  exit 0
fi

count=$(echo "$files" | wc -l | tr -d ' ')
echo "mutate:changed: testing ${count} file(s)${SHARD_COUNT:+ (shard $((SHARD_INDEX + 1)) of ${SHARD_COUNT})}"

if [ -n "$lines" ]; then
  echo "$files" >&3
  exit 0
fi

# Stryker's --mutate takes ONE comma-separated value; repeated flags
# overwrite each other (the CLI keeps only the last one), so join the list.
mutate_arg=$(echo "$files" | paste -sd, -)

# Stryker's `--incremental` is a VALUELESS flag (`.option('--incremental', ...)`
# in stryker-cli.js), so there is no `--incremental false` and no
# `--no-incremental` to override `incremental: true` in stryker.conf.json:
# passing a value makes Stryker read it as a config-file path and abort with
# `Invalid config file "false"`. Point the cache at a throwaway file instead. A
# file that does not exist has nothing to replay, so the run tests every mutant
# AND the reported score covers only the files this run mutated.
#
# `--force` was not enough: it re-tests every mutant but still READS the shared
# cache, and the score is computed over that ENTIRE report, folding in results
# for files the run never touched. That inflated a real 89.14 to 95.77 on
# 2026-08-30 and is why a local run and CI disagreed. The configured
# `incrementalFile` is left untouched, so a full `bun run mutate` keeps its
# cache and its speed.
incremental_dir=$(mktemp -d "${TMPDIR:-/tmp}/stryker-inc.XXXXXX")
trap 'rm -rf "$incremental_dir"' EXIT

bunx stryker run --incrementalFile "$incremental_dir/incremental.json" --mutate "$mutate_arg"

# Stryker's break judges the score of the whole run, so one weak file passes
# beside strong ones. The per-file gate holds each file that this run mutated
# to the same break (a file below 90 fails). It reads the json report of the
# run, reports/mutation/mutation.json in this folder.
set --
while IFS= read -r f; do set -- "$@" "$f"; done <<<"$files"
bun run "$(dirname "$0")/check-mutation-score.ts" "$@"
