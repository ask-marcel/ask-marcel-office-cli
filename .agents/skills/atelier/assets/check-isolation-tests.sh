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
# CONFIG: adjust the globs to the repo's route layout. Each matches at the repo root or under any
# workspace or module directory (packages/web/, billing-service/): until 2026-12-21 they were anchored
# at the root, so a monorepo's routes were never read. The Next.js App Router's route handlers
# (app/api/**/route.ts, or src/app/api/) are routes too.
ROUTE_GLOBS_TS='src/infra/http/'
ROUTE_GLOBS_NEXT='app/api/'
ROUTE_GLOBS_JAVA='src/main/java/.*/api/'
#
# This is the weakest of the five guards by design. The real contract is the
# per-endpoint test of references/isolation.md; this wire just refuses the
# common failure of landing a route with no isolation test at all. Health and
# public routes: name them *public* or *health* to exempt them (path convention,
# no inline suppression). src/infra/http/server.ts is a route file, not wiring: in the server
# archetype (references/architecture.md) it holds the route table, so its 404 test is server.test.ts.

set -euo pipefail

MODE="${1:-staged}"
# An unknown mode is a typo, never the staged default: `--All` passed as an empty staged
# scan until 2026-12-21 (exit 2, the usage error, so CI cannot mistake it for a finding).
case "$MODE" in staged|--all|--selftest) ;; *) echo "check-isolation-tests: unknown mode '$MODE' (expected one of: staged, --all, --selftest)" >&2; exit 2 ;; esac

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
  # 2026-12-21: a workspace route, a Next route handler and a Maven module's resource were never read
  repo f; rm -r src; mkdir -p packages/web/src/infra/http packages/web/app/api/invoices billing/src/main/java/b/api
  printf 'export const route = 1;\n' > packages/web/src/infra/http/invoices.ts
  expect 1 "--all, a workspace route with no test" --all
  git add packages/web/src/infra/http/invoices.ts
  expect 1 "staged workspace route, no test"
  t404 packages/web/src/infra/http/invoices.test.ts f; git add packages/web/src/infra/http/invoices.test.ts
  expect 0 "staged workspace route with its 404 test"
  expect 0 "--all, the workspace route with its 404 test" --all
  printf 'export const GET = 1;\n' > packages/web/app/api/invoices/route.ts
  expect 1 "--all, a Next route handler with no test" --all
  t404 packages/web/app/api/invoices/route.test.ts g
  printf 'class InvoiceResource {}\n' > billing/src/main/java/b/api/InvoiceResource.java
  expect 1 "--all, a module resource with no test" --all
  mkdir -p billing/src/test/java/b/api
  printf 'class InvoiceResourceTest {\n  @Test void crossTenant() { assertEquals(404, 404); }\n}\n' > billing/src/test/java/b/api/InvoiceResourceTest.java
  expect 0 "--all, the Next handler and the module resource with their 404 tests" --all
  # 2026-12-21: a test vouches only beside its route, named with the route's whole basename
  repo h; rm -r src; mkdir -p app/api/invoices app/api/orders app/api/orders/x
  printf 'export const GET = 1;\n' > app/api/orders/route.ts
  t404 app/api/invoices/route.test.ts h; git add app/api/invoices/route.test.ts app/api/orders/route.ts
  expect 1 "staged Next route, a same-name test staged beside another route"
  t404 app/api/orders/x/route.test.ts h2
  expect 1 "--all, a nested route's test does not vouch for its parent" --all
  repo i; rm -r src; mkdir -p src/main/java/app/api src/test/java/app/api src/test/java/app/other
  printf 'class InvoiceResource {}\n' > src/main/java/app/api/InvoiceResource.java
  printf 'class InvoiceLineTest {\n  @Test void t() { assertEquals(404, 404); }\n}\n' > src/test/java/app/api/InvoiceLineTest.java
  expect 1 "--all, a Java test sharing only the stem (InvoiceLineTest)" --all
  printf 'class InvoiceResourceTest {\n  @Test void t() { assertEquals(404, 404); }\n}\n' > src/test/java/app/other/InvoiceResourceTest.java
  expect 1 "--all, a Java test of the name in another package" --all
  mv src/test/java/app/other/InvoiceResourceTest.java src/test/java/app/api/
  expect 0 "--all, the Java test in the mirrored package" --all
  # 2026-12-22: server.ts holds the route table in the server archetype, so it is never exempt
  repo j; rm src/infra/http/documents.ts
  printf 'export const createHttpServer = (deps) => ({ fetch: async (req) => toResponse(await deps.read(req)) });\n' > src/infra/http/server.ts
  expect 1 "--all, a server.ts with no test" --all
  out=$(bash "$gate" --all 2>&1 || true)
  case "$out" in *"src/infra/http/server.ts lands with no test"*) ;; *) echo "selftest FAIL: server.ts is not named in the finding" >&2; fails=1 ;; esac
  t404 src/infra/http/server.test.ts j
  expect 0 "--all, a server.ts with its 404 test" --all
  [ "$fails" -eq 0 ] || exit 1
  echo "check-isolation-tests selftest: ok"
  exit 0
fi

# Both modes read the same globs and the same file list: --all (the CI mode) hardcoded
# src/infra/http and */api/* until 2026-09-27, so a repo that adjusted the globs was checked on
# commit and never in CI; and it ran find on the root src/ alone until 2026-12-21.
ROUTE_PATTERN="^(.*/)?(${ROUTE_GLOBS_TS}.*\.ts|${ROUTE_GLOBS_NEXT}.*\.ts|${ROUTE_GLOBS_JAVA}.*\.java)$"
route_files() {
  if [ "$MODE" = "--all" ]; then
    { git ls-files --cached --others --exclude-standard 2>/dev/null || true; } | grep -E "$ROUTE_PATTERN" || true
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
  local dir base mirror="" t
  dir=$(dirname "$1")
  base=$(basename "$1")
  base="${base%.*}"
  # A test vouches for a route only beside it: in the route's own directory (TypeScript, Next), or
  # in the mirrored test package of a Java module (billing/src/main/java/com/x/api ->
  # billing/src/test/java/com/x/api), named with the route's whole basename (isolation.md:
  # InvoiceResourceTest for InvoiceResource). Until 2026-12-21 any staged test of the same name
  # anywhere passed (invoices/route.test.ts for orders/route.ts), the search reached nested routes,
  # and a Java stem matched any class that began with it (InvoiceLineTest for InvoiceResource).
  case "$dir" in */src/main/java/*|src/main/java/*) mirror="${dir/src\/main\/java/src\/test\/java}" ;; esac
  # The matches land in a variable, never in a pipeline that ends in grep -q: until 2026-12-13 a
  # find on an absent folder and grep -q's early exit both failed a correct route under pipefail.
  local found staged
  found=$({ find "$dir" -maxdepth 1 -type f \( -name "*${base}*.test.ts" -o -name "*${base}*.test.tsx" \) 2>/dev/null || true
    [ -z "$mirror" ] || find "$mirror" -maxdepth 1 -type f -name "*${base}*.java" 2>/dev/null || true; } | sort -u \
    | while IFS= read -r t; do if [ -f "$t" ] && asserts_404 < "$t"; then echo "$t"; fi; done)
  [ -n "$found" ] && return 0
  # staged test files beside the route (not yet on disk under a commit); compared as strings, since
  # a Next route path carries regex characters ([id])
  staged=$({ git diff --cached --name-only 2>/dev/null || true; } | while IFS= read -r t; do
      case "$(dirname "$t")/$(basename "$t")" in
        "$dir/"*"$base"*.test.ts|"$dir/"*"$base"*.test.tsx) [ "$(dirname "$t")" = "$dir" ] || continue ;;
        "$mirror/"*"$base"*.java) [ -n "$mirror" ] && [ "$(dirname "$t")" = "$mirror" ] || continue ;;
        *) continue ;;
      esac
      if git show ":$t" 2>/dev/null | asserts_404; then echo "$t"; fi
    done)
  [ -n "$staged" ]
}

status=0
while IFS= read -r f; do
  [ -n "$f" ] || continue
  case "$f" in *.test.ts|*.test.tsx|*public*|*health*|*to-response*) continue ;; esac
  if ! has_404_test_near "$f"; then
    echo "  ╳ $f lands with no test named for it that asserts a 404 (rule 28: cross-tenant not_found)" >&2
    status=1
  fi
done < <(route_files)

[ "$status" -eq 0 ] || echo "  fix: ship the owner-A-token-vs-owner-B-resource test with the route (references/isolation.md)" >&2
exit "$status"
