#!/usr/bin/env bash
#
# Proves the mutation scope (scripts/mutation-scope.sh) and its two callers map
# a diff to the right files, so `mutate:changed` and `mutate:staged` can neither
# explode on a mass move nor pass having mutated nothing. Each case builds a
# throwaway repo, so the real history is never read; stryker is replaced by a
# fake `bunx` that records the files it was asked to mutate, and writes the
# json report that the per-file gate (check-mutation-score.ts) then reads.
#
# Why the cases exist:
#   - a move with only import edits mutates nothing: the package split moves
#     hundreds of files, and CI cannot mutate them all within its job limit;
#   - a logic edit inside a moved file is still mutated, and so is an exported
#     string that merely reads like an import: the import filter must not hide
#     real changes;
#   - run from a sub-folder, the repo-root paths git prints map to that folder:
#     a `^src/` filter on unmapped paths matched nothing and passed green;
#   - a diff that fails (no merge base) fails the run instead of reading as
#     "nothing changed".
#
# Run: bash scripts/mutation-scope-selftest.sh

set -euo pipefail

# A hook or an alias hands git its repository (GIT_DIR and the rest, one name per line); the self-test must never act on it.
unset $(git rev-parse --local-env-vars)

here=$(cd "$(dirname "$0")" && pwd)
# shellcheck source=scripts/mutation-scope.sh
. "$here/mutation-scope.sh"

failures=0
work=$(mktemp -d "${TMPDIR:-/tmp}/mutation-scope-selftest.XXXXXX")
trap 'rm -rf "$work"' EXIT

mkdir -p "$work/bin"
# Each mutated file gets one mutant: killed, or survived when
# FAKE_STRYKER_SURVIVED is set (a score of 0, below the break of 90).
cat > "$work/bin/bunx" <<'FAKE'
#!/usr/bin/env bash
mutate=""
while [ $# -gt 0 ]; do if [ "$1" = --mutate ]; then mutate=$2; echo "$2" > "$STRYKER_ARGS"; fi; shift; done
status=Killed
if [ -n "${FAKE_STRYKER_SURVIVED:-}" ]; then status=Survived; fi
mkdir -p reports/mutation
files=""
for f in $(echo "$mutate" | tr ',' ' '); do files="${files:+$files,}\"$f\":{\"mutants\":[{\"status\":\"$status\"}]}"; done
printf '{"thresholds":{"break":90},"config":{"mutate":"%s"},"files":{%s}}\n' "$mutate" "$files" > reports/mutation/mutation.json
FAKE
chmod +x "$work/bin/bunx"

expect() {
  if [ "$2" = "$3" ]; then
    echo "  ok    $1"
  else
    echo "  FAIL  $1"
    echo "        want: [$(echo "$2" | paste -sd, -)]"
    echo "        got:  [$(echo "$3" | paste -sd, -)]"
    failures=$((failures + 1))
  fi
}

new_repo() {
  mkdir -p "$work/$1/src/use-cases/ports" "$work/$1/src/domain" "$work/$1/pkg/src/use-cases"
  cd "$work/$1"
  git init -q
  git config user.email selftest@example.invalid
  git config user.name selftest
  # On by default, but a config can turn it off: the helper's explicit -M must carry it.
  git config diff.renames false
  printf "import { a } from './a.ts';\nimport {\n  b,\n} from './b.ts';\nexport const f = (): number => a + b;\nexport const hint = 'run it from \"the repo root\"';\n" > src/use-cases/x.ts
  for n in 1 2 3 4 5 6; do printf "export const f%s = (): number => %s;\n" "$n" "$n" >> src/use-cases/x.ts; done
  printf "export const g = (): number => 2;\n" > src/use-cases/y.ts
  printf "test('g', () => {});\n" > src/use-cases/y.test.ts
  printf "export type P = () => number;\n" > src/use-cases/ports/p.ts
  printf "export const d = (): number => 4;\n" > src/domain/d.ts
  printf "export const z = (): number => 5;\n" > pkg/src/use-cases/z.ts
  git add -A
  git commit -qm base
}

# Moves x.ts to $1 with its import specifiers rewritten, plus the sed edit $2.
move_x() {
  mkdir -p "$(dirname "$1")"
  git mv src/use-cases/x.ts "$1"
  sed -e "s#'./a.ts'#'../a.ts'#" -e "s#} from './b.ts'#} from '../b.ts'#" -e "${2:-}" "$1" > x.tmp
  mv x.tmp "$1"
  git add -A
}

edit_commit() {
  sed -e "$2" "$1" > x.tmp && mv x.tmp "$1"
  git add -A && git commit -qm edit
}

committed_scope() {
  scope_changed_paths HEAD~1...HEAD | scope_filter
}

rename_status() {
  git diff -M --name-status HEAD~1 HEAD | cut -c1 | sort -u | paste -sd, -
}

echo "mutation-scope selftest:"

new_repo move-imports-only
move_x src/use-cases/sub/x.ts && git commit -qm move
expect 'precondition: the import-only move is a rename' 'R' "$(rename_status)"
expect 'a move with only import edits mutates nothing' '' "$(committed_scope)"

new_repo move-with-logic
move_x src/use-cases/sub/x.ts 's/a + b/a - b/' && git commit -qm move
expect 'precondition: the logic move is a rename' 'R' "$(rename_status)"
expect 'a logic edit inside a moved file is mutated' 'src/use-cases/sub/x.ts' "$(committed_scope)"

new_repo staged-move
move_x src/use-cases/sub/x.ts
expect 'a staged pure move mutates nothing' '' "$(scope_changed_paths --cached | scope_filter)"

new_repo export-string
edit_commit src/use-cases/x.ts 's/the repo root/the package root/'
expect 'an exported string reading like an import is logic' 'src/use-cases/x.ts' "$(committed_scope)"

new_repo tests-and-ports
printf "test('g', () => { expect(1).toBe(1); });\n" > src/use-cases/y.test.ts
printf "export type P = () => string;\n" > src/use-cases/ports/p.ts
printf "test('shared', () => {});\n" > src/use-cases/shared.test.ts
edit_commit src/domain/d.ts 's/4/6/'
expect 'a changed test pulls in its source (none for a shared test); ports are never mutated' "$(printf 'src/domain/d.ts\nsrc/use-cases/y.ts')" "$(committed_scope)"

new_repo sub-folder
git config diff.relative true
edit_commit pkg/src/use-cases/z.ts 's/5/7/'
expect 'a run at the root ignores another folder' '' "$(committed_scope)"
expect 'a run from the folder maps repo-root paths to it' 'src/use-cases/z.ts' "$(cd pkg && committed_scope)"

new_repo cross-folder-move
move_x pkg/src/use-cases/x.ts && git commit -qm move
expect 'a pure move into another folder mutates nothing there' '' "$(cd pkg && committed_scope)"
edit_commit pkg/src/use-cases/x.ts 's/a + b/a * b/'
expect 'a logic edit after the move is mutated from its folder only' 'src/use-cases/x.ts' "$(cd pkg && committed_scope)"
expect 'and not from the root' '' "$(committed_scope)"

new_repo untracked
printf "export const n = (): number => 8;\n" > src/domain/n.ts
printf "export const m = (): number => 9;\n" > pkg/src/use-cases/m.ts
expect 'an untracked source is mutated from the root' 'src/domain/n.ts' "$(scope_untracked | scope_filter)"
expect 'an untracked source is mutated from its folder' 'src/use-cases/m.ts' "$(cd pkg && scope_untracked | scope_filter)"

new_repo callers
edit_commit src/use-cases/y.ts 's/2/3/'
export STRYKER_ARGS="$work/stryker-args"
rm -f "$STRYKER_ARGS"
PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE=HEAD~1 bash "$here/mutate-changed.sh" > /dev/null
expect 'mutate:changed hands stryker the changed file' 'src/use-cases/y.ts' "$(cat "$STRYKER_ARGS" 2>/dev/null || true)"
status=0
FAKE_STRYKER_SURVIVED=1 PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE=HEAD~1 bash "$here/mutate-changed.sh" > /dev/null 2>&1 || status=$?
expect 'mutate:changed fails on a changed file below the break score' 'failed' "$([ "$status" -ne 0 ] && echo failed || echo passed)"
printf "export const u = (): number => 1;\n" > src/domain/u.ts
PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE=HEAD bash "$here/mutate-changed.sh" > /dev/null
expect 'mutate:changed hands stryker an untracked file' 'src/domain/u.ts' "$(cat "$STRYKER_ARGS" 2>/dev/null || true)"
rm -f src/domain/u.ts
sed -e 's/4/7/' src/domain/d.ts > x.tmp && mv x.tmp src/domain/d.ts
PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE=HEAD bash "$here/mutate-changed.sh" > /dev/null
expect 'mutate:changed hands stryker an unstaged edit' 'src/domain/d.ts' "$(cat "$STRYKER_ARGS" 2>/dev/null || true)"
git checkout -q -- src/domain/d.ts
unrelated=$(git commit-tree "$(git hash-object -t tree /dev/null)" -m unrelated)
status=0
PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE="$unrelated" bash "$here/mutate-changed.sh" > /dev/null 2>&1 || status=$?
expect 'mutate:changed fails when a diff fails (no merge base)' 'failed' "$([ "$status" -ne 0 ] && echo failed || echo passed)"
rm -f "$STRYKER_ARGS"
edit_commit src/domain/d.ts 's/4/5/'
git reset -q --soft HEAD~1
PATH="$work/bin:$PATH" bash "$here/mutate-staged.sh" > /dev/null
expect 'mutate:staged hands stryker the staged file' 'src/domain/d.ts' "$(cat "$STRYKER_ARGS" 2>/dev/null || true)"
status=0
FAKE_STRYKER_SURVIVED=1 PATH="$work/bin:$PATH" bash "$here/mutate-staged.sh" > /dev/null 2>&1 || status=$?
expect 'mutate:staged fails on a staged file below the break score' 'failed' "$([ "$status" -ne 0 ] && echo failed || echo passed)"

# Shards: CI divides a large scope over parallel jobs. Each file goes to
# exactly one shard, every file goes to one, and no shard setting keeps all.
four=$(printf 'src/a.ts\nsrc/b.ts\nsrc/c.ts\nsrc/d.ts\nsrc/e.ts\n')
expect 'no shard setting keeps every file' "$four" "$(echo "$four" | scope_shard)"
expect 'shard 0 of 2 takes the first, third and fifth file' "$(printf 'src/a.ts\nsrc/c.ts\nsrc/e.ts')" "$(echo "$four" | SHARD_INDEX=0 SHARD_COUNT=2 scope_shard)"
expect 'shard 1 of 2 takes the second and fourth file' "$(printf 'src/b.ts\nsrc/d.ts')" "$(echo "$four" | SHARD_INDEX=1 SHARD_COUNT=2 scope_shard)"
expect 'the shards together hold every file once' "$four" "$(for i in 0 1 2; do echo "$four" | SHARD_INDEX=$i SHARD_COUNT=3 scope_shard; done | sort)"
status=0
echo "$four" | SHARD_INDEX=2 SHARD_COUNT=2 scope_shard > /dev/null 2>&1 || status=$?
expect 'a shard index past the count fails' 'failed' "$([ "$status" -ne 0 ] && echo failed || echo passed)"
status=0
echo "$four" | SHARD_INDEX=0 scope_shard > /dev/null 2>&1 || status=$?
expect 'a shard index without a count fails' 'failed' "$([ "$status" -ne 0 ] && echo failed || echo passed)"
rm -f "$STRYKER_ARGS"
edit_commit src/domain/d.ts 's/5/6/'
edit_commit src/use-cases/y.ts 's/3/4/'
PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE=HEAD~2 SHARD_INDEX=1 SHARD_COUNT=2 bash "$here/mutate-changed.sh" > /dev/null
expect 'mutate:changed hands stryker only the files of its shard' 'src/use-cases/y.ts' "$(cat "$STRYKER_ARGS" 2>/dev/null || true)"
status=0
PATH="$work/bin:$PATH" MUTATE_NO_FETCH=1 BASE=HEAD~2 SHARD_INDEX=2 SHARD_COUNT=2 bash "$here/mutate-changed.sh" > /dev/null 2>&1 || status=$?
expect 'mutate:changed fails on a bad shard setting' 'failed' "$([ "$status" -ne 0 ] && echo failed || echo passed)"

# A run from a hook or an alias (GIT_DIR set): a child run on a throwaway victim must leave it as it was.
if [ -z "${MUTATION_SCOPE_SELFTEST_CHILD:-}" ]; then
  # A worktree's git dir does not end in /.git, which is what lets a stray git init mark it bare.
  git init -q --separate-git-dir "$work/victim-git" "$work/victim"
  before=$(cat "$work/victim-git/config" "$work/victim-git/HEAD"; find "$work/victim-git/refs")
  MUTATION_SCOPE_SELFTEST_CHILD=1 GIT_DIR="$work/victim-git" bash "$here/mutation-scope-selftest.sh" > /dev/null 2>&1 || true
  expect 'a run with GIT_DIR set leaves the surrounding repository alone' "$before" "$(cat "$work/victim-git/config" "$work/victim-git/HEAD"; find "$work/victim-git/refs")"
fi

if [ "$failures" -gt 0 ]; then
  echo "mutation-scope selftest: ${failures} case(s) failed" >&2
  exit 1
fi
echo "mutation-scope selftest: passed (a run with GIT_DIR set leaves the surrounding repository alone)"
