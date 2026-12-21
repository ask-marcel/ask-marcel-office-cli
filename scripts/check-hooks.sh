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
# See atelier references/workflow.md (Install once per clone).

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
  # A hook or an alias hands git its repository (GIT_DIR and the rest, one name per line); the self-test must never act on it.
  unset $(git rev-parse --local-env-vars)
  # Git reads the global, system and environment config too; the self-test sees only its own clone.
  local -x GIT_CONFIG_GLOBAL=/dev/null GIT_CONFIG_NOSYSTEM=1 GIT_CONFIG_COUNT=0 GIT_CONFIG_PARAMETERS=''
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
  if [ -z "${CHECK_HOOKS_SELFTEST_CHILD:-}" ]; then
    printf '[core]\n\thooksPath = %s\n' "$work/other" >"$work/global"
    got=$(CHECK_HOOKS_SELFTEST_CHILD=1 GIT_CONFIG_GLOBAL="$work/global" GIT_CONFIG_COUNT=1 GIT_CONFIG_KEY_0=core.hooksPath \
      GIT_CONFIG_VALUE_0="$work/other" GIT_CONFIG_PARAMETERS="'core.hooksPath'='$work/other'" bash "${BASH_SOURCE[0]}" --selftest 2>&1) ||
      { echo "check-hooks: SELFTEST FAILED, a hooksPath in the global or environment config leaks into the self-test: $got" >&2; status=1; }
    # A worktree's git dir does not end in /.git, which is what lets a stray git init mark it bare.
    git init -q --separate-git-dir "$work/victim-git" "$work/victim"
    git -C "$work/victim" config core.hooksPath .githooks
    local before
    before=$(cat "$work/victim-git/config" "$work/victim-git/HEAD"; find "$work/victim-git/refs")
    got=$(CHECK_HOOKS_SELFTEST_CHILD=1 GIT_DIR="$work/victim-git" bash "${BASH_SOURCE[0]}" --selftest 2>&1) || true
    if [ "$before" != "$(cat "$work/victim-git/config" "$work/victim-git/HEAD"; find "$work/victim-git/refs")" ]; then
      echo "check-hooks: SELFTEST FAILED, a self-test run from a hook or an alias (GIT_DIR set) changed the surrounding repository: $got" >&2
      status=1
    fi
  fi
  if [ "$status" = 0 ]; then
    echo "check-hooks: selftest passed (unset, elsewhere and another absolute path are refused; .githooks passes; CI is silent; outside config and GIT_DIR are ignored)"
  fi
  return "$status"
}

case "${1:-}" in
  --selftest) selftest ;;
  "") check ;;
  *) echo "usage: check-hooks.sh [--selftest]" >&2; exit 2 ;;
esac
