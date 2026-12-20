#!/usr/bin/env bash
#
# Rule 28 tripwire: every new owner-scoped endpoint ships its cross-tenant test.
#
# Heuristic: a NEW STAGED route/resource file (under the route globs below) must
# be accompanied by a test file, staged or existing, named for the route (the
# route's basename appears in the test's filename: invoices.ts and
# invoices.test.ts, InvoiceResource.java and InvoiceResourceTest.java) whose
# body asserts a 404 inside a test block (a non-comment line carrying 404
# after a `test(` / `it(` / `@Test` marker). `--all` audits every route file in
# the tree instead.
#
# Before 2026-09-02 any test file in the directory containing the characters
# 404, in a comment or a TODO, satisfied it; the stricter shape still proves
# only that a named test asserts 404 somewhere, not that it asserts the right
# thing.
#
# CONFIG: adjust the globs to the repo's route layout.
ROUTE_GLOBS_TS='src/infra/http/'
ROUTE_GLOBS_JAVA='src/main/java/.*/api/'
#
# This is the weakest of the five guards by design. The real contract is the
# per-endpoint test of references/isolation.md; this wire just refuses the
# common failure of landing a route with no isolation test at all. Health and
# public routes: name them *public* or *health* to exempt them (path convention,
# no inline suppression).

set -euo pipefail

MODE="${1:-staged}"

# --selftest builds throwaway repos and proves the guard both ways in both modes, so a change
# to it cannot quietly fail a correct repo again (canon 15.10). The cases are the 2026-12-13
# report's: --all in a TypeScript repo (no src/test) and two or more tests named for one route.
if [ "$MODE" = "--selftest" ]; then
  gate=$(cd "$(dirname "$0")" && pwd)/$(basename "$0")
  tmp=$(mktemp -d)
  trap "rm -rf '$tmp'" EXIT
  fails=0
  t404() { printf "test('%s', () => { expect(404).toBe(404); });\n" "$2" > "$1"; }
  repo() { # $1 = name: a fresh repo with one route file on disk
    rm -rf "${tmp:?}/$1"; mkdir -p "$tmp/$1/src/infra/http"; cd "$tmp/$1"
    git init -q . && git config user.email t@e.st && git config user.name t
    printf 'export const route = 1;\n' > src/infra/http/documents.ts
  }
  expect() { # $1 = exit wanted, $2 = case, rest = guard args
    local want=$1 name=$2 rc=0; shift 2
    bash "$gate" "$@" >/dev/null 2>&1 || rc=$?
    [ "$rc" -eq "$want" ] || { echo "selftest FAIL: $name (exit $rc, wanted $want)" >&2; fails=1; }
  }
  repo a; t404 src/infra/http/documents.test.ts a
  expect 0 "--all, one 404 test, no src/test" --all
  for i in 2 3 4 5 6 7 8; do t404 "src/infra/http/documents-$i.test.ts" "a$i"; done
  expect 0 "--all, eight 404 tests, no src/test" --all
  mkdir -p src/test/java
  expect 0 "--all, eight 404 tests, src/test present" --all
  repo b; printf "test('lists', () => { expect(1).toBe(1); });\n" > src/infra/http/documents.test.ts
  expect 1 "--all, a test with no 404" --all
  repo c
  expect 1 "--all, no test" --all
  repo d; git add src/infra/http/documents.ts
  expect 1 "staged route, no test"
  t404 src/infra/http/documents.test.ts d; git add src/infra/http/documents.test.ts; rm src/infra/http/documents.test.ts
  expect 0 "staged route, the test only in the index"
  t404 src/infra/http/documents.test.ts d; t404 src/infra/http/documents-delete.test.ts d2
  git add src/infra/http
  expect 0 "staged route, two tests staged and on disk"
  repo e; rm src/infra/http/documents.ts
  mkdir -p src/main/java/app/api src/test/java/app/api
  printf 'class InvoiceResource {}\n' > src/main/java/app/api/InvoiceResource.java
  printf 'class InvoiceResourceTest {\n  @Test void crossTenant() { assertEquals(404, 404); }\n}\n' > src/test/java/app/api/InvoiceResourceTest.java
  printf 'class InvoiceResourceIsolationTest {\n  @Test void delete() { assertEquals(404, 404); }\n}\n' > src/test/java/app/api/InvoiceResourceIsolationTest.java
  expect 0 "--all, two Java 404 tests for one resource" --all
  [ "$fails" -eq 0 ] || exit 1
  echo "check-isolation-tests selftest: ok"
  exit 0
fi

# Both modes read the same globs: --all (the CI mode) hardcoded src/infra/http and
# */api/* until 2026-09-27, so a repo that adjusted the globs was checked on commit
# and never in CI.
ROUTE_PATTERN="^(${ROUTE_GLOBS_TS}.*\.ts|${ROUTE_GLOBS_JAVA}.*\.java)$"
route_files() {
  if [ "$MODE" = "--all" ]; then
    find src -type f \( -name '*.ts' -o -name '*.java' \) 2>/dev/null | grep -E "$ROUTE_PATTERN" || true
  else
    git diff --cached --name-only --diff-filter=A 2>/dev/null | grep -E "$ROUTE_PATTERN" || true
  fi
}

asserts_404() { # stdin = a test file's content; exit 0 when a test block carries a 404
  awk '
    /^[[:space:]]*(\/\/|\*|\/\*)/ { next }
    { sub(/[[:space:]]*\/\/.*$/, "") }
    /(^|[^A-Za-z_])(test|it)\(|@Test/ { inblock = 1 }
    inblock && /404/ { found = 1 }
    END { exit found ? 0 : 1 }'
}

has_404_test_near() { # $1 = route file
  local dir base stem t
  dir=$(dirname "$1")
  base=$(basename "$1")
  base="${base%.*}"
  stem="${base%Resource}"
  # Same-dir tests and the mirrored Java test tree, named for the route. The matches land in a
  # variable, never in a pipeline that ends in grep -q: until 2026-12-13 both failed a correct
  # route under pipefail. find on an absent src/test (every TypeScript repo) exits 1, and grep -q
  # closed the pipe at the first match, so a second matching test died on SIGPIPE (141).
  local found staged
  found=$({ find "$dir" -type f \( -name "*${base}*.test.ts" -o -name "*${base}*.test.tsx" \) 2>/dev/null || true
    find src/test -type f -name "*${stem}*.java" 2>/dev/null || true; } | sort -u \
    | while IFS= read -r t; do if [ -f "$t" ] && asserts_404 < "$t"; then echo "$t"; fi; done)
  [ -n "$found" ] && return 0
  # staged test files named for the route (not yet on disk under a commit)
  staged=$({ git diff --cached --name-only 2>/dev/null || true; } \
    | { grep -E "(${base}[^/]*\.test\.tsx?|${stem}[^/]*\.java)$" || true; } \
    | while IFS= read -r t; do if git show ":$t" 2>/dev/null | asserts_404; then echo "$t"; fi; done)
  [ -n "$staged" ]
}

status=0
while IFS= read -r f; do
  [ -n "$f" ] || continue
  case "$f" in *.test.ts|*public*|*health*|*to-response*) continue ;; esac
  if ! has_404_test_near "$f"; then
    echo "  ╳ $f lands with no test named for it that asserts a 404 (rule 28: cross-tenant not_found)" >&2
    status=1
  fi
done < <(route_files)

[ "$status" -eq 0 ] || echo "  fix: ship the owner-A-token-vs-owner-B-resource test with the route (references/isolation.md)" >&2
exit "$status"
