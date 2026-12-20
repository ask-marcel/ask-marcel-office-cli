#!/usr/bin/env bash
#
# Says plainly when the git hooks of this repository are off.
#
# Git runs .githooks/pre-commit and .githooks/commit-msg only when the
# core.hooksPath of the clone points at .githooks. That setting lives in the
# local config of each clone, never in the repository, so a new clone commits
# with no size, secret, lint or message check and prints nothing. It cost
# three times (.claude/LESSONS.md, core.hooksPath). The fix is one command per
# clone; this check makes its absence visible:
#
#   git config core.hooksPath .githooks
#
# A linked worktree (git worktree add) shares the config of its clone, so the
# one command switches the hooks on in every worktree; the relative value
# resolves to the .githooks of each worktree.
#
# `bun install` runs this check (the prepare script of the root package.json)
# and only warns: it never writes the git config. `bun run check:hooks` runs it
# alone. CI runs every gate itself, so the check is silent there (CI is set),
# and outside a git work tree.
#
#   bash scripts/check-hooks.sh             exit 0 when the hooks are on, 1 when off
#   bash scripts/check-hooks.sh --selftest  prove it fails when the hooks are off
#
# See skills/atelier/references/workflow.md (Install once per clone).

set -euo pipefail

check() {
  if [ -n "${CI:-}" ]; then return 0; fi
  local top value path resolved=""
  top=$(git rev-parse --show-toplevel 2>/dev/null) || return 0
  value=$(git config --get core.hooksPath || true)
  if [ -n "$value" ]; then
    case "$value" in /*) path=$value ;; *) path="$top/$value" ;; esac
    resolved=$(cd "$path" 2>/dev/null && pwd -P || true)
  fi
  if [ -n "$resolved" ] && [ "$resolved" = "$(cd "$top/.githooks" && pwd -P)" ]; then
    return 0
  fi
  cat <<EOF >&2
  ╳ GIT HOOKS ARE OFF in this clone (core.hooksPath is '${value:-unset}', not .githooks)
  A commit here skips the size, secret, lint, typecheck and message checks.
  Switch them on once per clone (every worktree of the clone shares it):
      git config core.hooksPath .githooks
EOF
  return 1
}

selftest() {
  local work status=0 got
  work=$(mktemp -d "${TMPDIR:-/tmp}/check-hooks-selftest.XXXXXX")
  trap 'rm -rf "$work"' RETURN
  git init -q "$work/repo"
  mkdir -p "$work/repo/.githooks" "$work/repo/sub" "$work/other"
  # expect <label> <exit code> <text the output holds, or empty>
  expect() {
    local code=0
    got=$(cd "$work/repo/sub" && check 2>&1) || code=$?
    if [ "$code" != "$2" ] || { [ -n "$3" ] && [[ "$got" != *"$3"* ]]; }; then
      echo "check-hooks: SELFTEST FAILED, $1: exit $code, wanted $2: $got" >&2
      status=1
    fi
  }
  local CI=""
  expect 'a clone with no core.hooksPath is refused' 1 "core.hooksPath is 'unset'"
  git -C "$work/repo" config core.hooksPath .git/hooks
  expect 'a clone whose hooks point elsewhere is refused' 1 "core.hooksPath is '.git/hooks'"
  git -C "$work/repo" config core.hooksPath "$work/other"
  expect 'an absolute path to another folder is refused' 1 'git config core.hooksPath .githooks'
  git -C "$work/repo" config core.hooksPath .githooks
  expect 'the documented value passes, from a subfolder too' 0 ''
  git -C "$work/repo" config core.hooksPath "$work/repo/.githooks"
  expect 'an absolute path to .githooks passes' 0 ''
  git -C "$work/repo" config --unset core.hooksPath
  CI=true
  expect 'CI is silent, it runs every gate itself' 0 ''
  if [ "$status" = 0 ]; then
    echo "check-hooks: selftest passed (unset, elsewhere and another absolute path are refused; .githooks passes; CI is silent)"
  fi
  return "$status"
}

case "${1:-}" in
  --selftest) selftest ;;
  "") check ;;
  *) echo "usage: check-hooks.sh [--selftest]" >&2; exit 2 ;;
esac
