#!/usr/bin/env bash
#
# Rule 30 tripwire: data changes are additive and reversible.
#
# Checks STAGED ADDED LINES (`--all` scans the tree for adopt-mode audits).
#
# What it catches:
#   1. A hard delete in application code:  db.delete( | tx.delete( | trx.delete( | deleteMany( |
#      deleteById( | deleteAll( | DELETE FROM
#      Exception by PATH convention, never inline: files whose path contains
#      erasure, retention, prune, or sweep (the sanctioned rule-30 exceptions:
#      privacy subject-erasure and the retention sweep).
#   2. A destructive in-place schema change in a NEW migration:
#      DROP COLUMN | DROP TABLE | RENAME COLUMN | RENAME TO | TRUNCATE | ALTER COLUMN ... TYPE |
#      ALTER TABLE ... DROP <column> (the COLUMN keyword is optional in SQL) | Kysely's
#      dropColumn( dropTable( renameColumn( renameTo(
#      A migration is a path naming `migration`, or drizzle-kit's default `drizzle/` folder.
#      Exception by NAME convention: a migration whose filename contains
#      "contract" is the deliberate contract step of expand-contract.
#
# Every exemption is matched against the PATH of a hit (the part before the
# first colon of a `path: content` or `path:line:content` line), never against
# the content, so a comment naming the exception cannot exempt the line it sits
# on (a `// retention` beside a hard delete, a `-- contract` beside a DROP;
# found 2026-09-02).
#
# Collection APIs (Map.delete, Set.delete, cache.delete) are not matched.
# A tripwire, not a proof (see skills/atelier/references/reliability.md).

set -euo pipefail

MODE="${1:-staged}"
# An unknown mode is a typo, never the staged default: `--All` passed as an empty staged
# scan until 2026-12-21 (exit 2, the usage error, so CI cannot mistake it for a finding).
case "$MODE" in staged|--all) ;; *) echo "check-data-lifecycle: unknown mode '$MODE' (expected one of: staged, --all)" >&2; exit 2 ;; esac

# SQL is case-insensitive, so a lowercase statement is a statement (`delete from` in a
# quoted query and `drop table` in a migration passed until 2026-09-27). The DDL is
# matched case-insensitively because only migration files are read; in application
# code the lowercase form counts only as a quoted SQL string, so a comment saying
# "delete from the cache" stays prose.
HARD_DELETE='((db|tx|trx)\.delete\(|deleteMany\(|deleteById\(|deleteAll\(|DELETE[[:space:]]+FROM|['"'"'"`][[:space:]]*[Dd][Ee][Ll][Ee][Tt][Ee][[:space:]]+[Ff][Rr][Oo][Mm][[:space:]])'
# A coarse line filter; ddl_hits below decides. Until 2026-12-21 the Kysely builder calls, an
# `ALTER TABLE t DROP col` with no COLUMN keyword and the drizzle/ folder all passed.
DESTRUCTIVE_DDL='(DROP|RENAME|TRUNCATE|ALTER[[:space:]]+COLUMN|dropColumn|dropTable|renameColumn|renameTo)'
MIGRATION_PATHS='^[^:]*([Mm]igration|(^|/)drizzle/)'
# Path-anchored: `[^:]*` stops at the first colon, so only the path is read.
EXEMPT_PATHS='^[^:]*(erasure|retention|prune|sweep)'
TEST_PATHS='^[^:]*(\.test\.|test-helpers/|src/test/)'
CONTRACT_PATHS='^[^:]*[Cc]ontract'

# The source roots: src, and each packages/<app>/src of a workspace (the Next.js layout). Until
# 2026-12-13 every mode read the root src alone, so a monorepo's code was never read.
# The Next.js App Router's app/ and packages/<app>/app are roots too (a route handler deletes there);
# until 2026-12-21 they were never read.
src_roots() { for r in src packages/*/src app packages/*/app; do [ -d "$r" ] && echo "$r"; done; true; }

staged_added() { # $@ = path globs; header-aware, so an added line starting with `+` is read
  git diff --cached -U0 -- "$@" \
    | awk '/^diff --git /{h=1; next} h && /^\+\+\+ /{f=substr($0,7); next} /^@@/{h=0; next} !h && /^\+/{print f": "substr($0,2)}' || true
}

# Keeps the `path: content` lines whose content is a destructive change. Case-insensitive; a
# DROP of a constraint, default, NOT NULL, index, identity or expression loses no data.
ddl_hits() {
  awk '{
    c = $0; sub(/^[^:]*:([0-9]+:)?/, "", c); c = tolower(c)
    hit = c ~ /drop[ \t]+(column|table)|rename[ \t]+(column|to)|truncate|alter[ \t]+column[^;]*type/ \
       || c ~ /\.(dropcolumn|droptable|renamecolumn|renameto)\(/
    if (!hit && c ~ /alter[ \t]+table/) {
      gsub(/drop[ \t]+(constraint|default|not[ \t]+null|index|identity|expression)/, "", c)
      hit = c ~ /[ \t,]drop[ \t]/
    }
    if (hit) print
  }'
}

status=0

# 1. Hard deletes in application code (src/**, tests exempt, exception paths exempt).
if [ "$MODE" = "--all" ]; then
  roots=$(src_roots)
  # shellcheck disable=SC2086 # the roots hold no space: src and packages/<app>/src
  hits=$([ -z "$roots" ] || grep -rEn "$HARD_DELETE" --include='*.ts' --include='*.tsx' --include='*.java' $roots 2>/dev/null || true)
else
  hits=$(staged_added 'src/' 'packages/*/src/*' 'app/' 'packages/*/app/*' | grep -E "$HARD_DELETE" || true)
fi
hits=$(echo "$hits" | grep -v -E "$TEST_PATHS" | grep -v -E "$EXEMPT_PATHS" | grep -v '^$' || true)
if [ -n "$hits" ]; then
  echo "  ╳ hard delete in application code (rule 30: soft-delete by default):" >&2
  echo "$hits" | sed 's/^/    /' >&2
  status=1
fi

# 2. Destructive DDL in new migrations (contract-step files exempt by name).
if [ "$MODE" = "--all" ]; then
  ddl=$(grep -rinE "$DESTRUCTIVE_DDL" --include='*.sql' --include='*.ts' \
          --exclude-dir=node_modules --exclude-dir=.git --exclude-dir=.stryker-tmp --exclude-dir=dist --exclude-dir=build \
          . 2>/dev/null | sed 's|^\./||' | grep -E "$MIGRATION_PATHS" | ddl_hits || true)
else
  ddl=$(staged_added '*migration*' '*Migration*' '*drizzle/*' | grep -E "$MIGRATION_PATHS" | grep -iE "$DESTRUCTIVE_DDL" | ddl_hits || true)
fi
ddl=$(echo "$ddl" | grep -v -E "$CONTRACT_PATHS" | grep -v '^$' || true)
if [ -n "$ddl" ]; then
  echo "  ╳ destructive schema change outside a contract-step migration (rule 30: expand-contract):" >&2
  echo "$ddl" | sed 's/^/    /' >&2
  status=1
fi

[ "$status" -eq 0 ] || echo "  fix: deletedAt stamp / expand then contract; exceptions live in erasure|retention paths or *contract* migrations (references/reliability.md)" >&2
exit "$status"
