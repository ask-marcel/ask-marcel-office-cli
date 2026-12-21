#!/usr/bin/env bash
#
# Proves the commit-msg hook (.githooks/commit-msg) can fail: each case writes a
# message file the way git does and runs the hook on it. A hook that only ever
# passed would look the same as one that was never installed, so every
# rejection the grammar promises has a case here.
#
# Why the cases exist:
#   - the repo's own headers (a scope, a breaking `!`) and git's generated ones
#     (Merge, Revert, fixup!) must pass, or the hook trains --no-verify;
#   - the comment lines git appends to the template are not the header;
#   - no type, an unlisted type, a capitalised type, a trailing period, a header
#     past 100 characters and an empty message must each be rejected;
#   - the CI re-check (check-commit-messages.sh) must fail a pushed range that
#     holds one bad header and pass a clean one, in a throwaway repo, so the
#     real history is never read.
#
# Run: bash scripts/commit-msg-selftest.sh

set -euo pipefail

# A hook or an alias hands git its repository (GIT_DIR and the rest, one name per line); the self-test must never act on it.
unset $(git rev-parse --local-env-vars)

here=$(cd "$(dirname "$0")" && pwd)
hook="$here/../.githooks/commit-msg"
failures=0
work=$(mktemp -d "${TMPDIR:-/tmp}/commit-msg-selftest.XXXXXX")
trap 'rm -rf "$work"' EXIT

# expect <accept|reject> <label> <message>
expect() {
  local got=accept
  printf '%s\n' "$3" > "$work/COMMIT_EDITMSG"
  bash "$hook" "$work/COMMIT_EDITMSG" > /dev/null 2>&1 || got=reject
  if [ "$got" = "$1" ]; then
    echo "  ok    $2"
  else
    echo "  FAIL  $2 (expected $1, got $got)"
    failures=$((failures + 1))
  fi
}

expect accept 'type and scope' 'fix(qa): call the reply and forward draft smokes with --comment'
expect accept 'breaking change marker' 'refactor(cli)!: remove the update command'
expect accept 'header after template comments, with a body' $'# Please enter the commit message\n\ndocs: record the shipped gates\n\nA body line.'
expect accept 'git merge header' "Merge branch 'main' into claude/admiring-brown-h2ac2z"
expect accept 'git revert header' 'Revert "feat(fs): atomic replace"'
expect accept 'git fixup header' 'fixup! fix(qa): call the smokes with --comment'
expect reject 'no type' 'update the smokes'
expect reject 'unlisted type' 'wip: half of the smokes'
expect reject 'capitalised type' 'Fix: call the smokes with --comment'
expect reject 'trailing period' 'fix(qa): call the smokes with --comment.'
expect accept 'header of exactly 100 characters' "fix(qa): $(printf 'x%.0s' $(seq 1 91))"
expect reject 'header over 100 characters' "fix(qa): $(printf 'x%.0s' $(seq 1 92))"
expect reject 'empty message' '# only a comment'

# range_expect <pass|fail> <label> <range>, run inside the throwaway repo
range_expect() {
  local got=pass
  (cd "$work/repo" && COMMIT_MSG_HOOK="$hook" bash "$here/check-commit-messages.sh" "$3") > /dev/null 2>&1 || got=fail
  if [ "$got" = "$1" ]; then
    echo "  ok    $2"
  else
    echo "  FAIL  $2 (expected $1, got $got)"
    failures=$((failures + 1))
  fi
}

commit() {
  git -C "$work/repo" -c user.name=selftest -c user.email=selftest@example.invalid -c commit.gpgsign=false \
    commit -q --allow-empty --no-verify -m "$1"
}

git init -q "$work/repo"
commit 'chore: start'
commit 'feat(qa): a clean header'
commit 'wip half done'
range_expect pass 'pushed range of clean headers' 'HEAD~2..HEAD~1'
range_expect fail 'pushed range holding one bad header' 'HEAD~2..HEAD'

# A run from a hook or an alias (GIT_DIR set): a child run on a throwaway victim must leave it as it was.
if [ -z "${COMMIT_MSG_SELFTEST_CHILD:-}" ]; then
  # A worktree's git dir does not end in /.git, which is what lets a stray git init mark it bare.
  git init -q --separate-git-dir "$work/victim-git" "$work/victim"
  before=$(cat "$work/victim-git/config" "$work/victim-git/HEAD"; find "$work/victim-git/refs")
  COMMIT_MSG_SELFTEST_CHILD=1 GIT_DIR="$work/victim-git" bash "$here/commit-msg-selftest.sh" > /dev/null 2>&1 || true
  if [ "$before" = "$(cat "$work/victim-git/config" "$work/victim-git/HEAD"; find "$work/victim-git/refs")" ]; then
    echo "  ok    a run with GIT_DIR set leaves the surrounding repository alone"
  else
    echo "  FAIL  a run with GIT_DIR set changed the surrounding repository"
    failures=$((failures + 1))
  fi
fi

if [ "$failures" -ne 0 ]; then
  echo "commit-msg selftest: ${failures} case(s) failed" >&2
  exit 1
fi
echo "commit-msg selftest: all cases passed (a run with GIT_DIR set leaves the surrounding repository alone)"
