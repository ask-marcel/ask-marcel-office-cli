#!/usr/bin/env bash
#
# Rule 15 tripwire, Java variant: no inline ignore, ever.
#
# Checks the STAGED ADDED LINES of *.java files under any src/ directory, the root's
# and every Maven module's (`--all` scans the tree for adopt-mode audits and for CI,
# where the staged index does not exist). Until 2026-12-21 both modes read the root
# src/ alone and matched the annotation's simple name only, so a module's
# @SuppressWarnings("PMD") and the fully qualified @java.lang.SuppressWarnings passed.
#
# What it catches, as text, so no tool's own suppression mechanism can hide it:
#   @SuppressWarnings(...)   javac and PMD honour it, and PMD honours it even on
#                            the rule that bans it (@SuppressWarnings("PMD")
#                            suppresses its own report), which is why the
#                            NoSuppressWarnings XPath rule in pmd-ruleset.xml is
#                            defence in depth and this grep is the authority
#   @SuppressFBWarnings      SpotBugs
#   // NOPMD                 PMD's marker; the canonical pom also sets an impossible
#                            suppressMarker so the comment is inert either way
#   // NOSONAR               SonarQube / SonarLint
#   // CHECKSTYLE:OFF        Checkstyle (and CHECKSTYLE.OFF)
#   // noinspection          IntelliJ
#
#   @TestMethodOrder, @TestClassOrder   in test sources: a class that fixes its own order opts
#                            out of the random one (rule 36), and an order-dependent suite then
#                            stays green under every seed. @Order alone passes: it ranks JUnit
#                            extensions, and moves no test without one of these two
#
# Test code is in scope too: rule 15 has no test carve-out (a suppressed test
# is a suppressed finding). The fix is never the comment: refactor, or change
# the rule's severity at project level with a reason (references/workflow.md,
# Zero warnings; no inline ignores).
#
#   bash scripts/check-no-suppressions.sh          # staged (the fast hook)
#   bash scripts/check-no-suppressions.sh --all    # the tree (CI, adopt mode)

set -euo pipefail

MODE="${1:-staged}"
# An unknown mode is a typo, never the staged default: `--All` passed as an empty staged
# scan until 2026-12-21 (exit 2, the usage error, so CI cannot mistake it for a finding).
case "$MODE" in staged|--all) ;; *) echo "check-no-suppressions: unknown mode '$MODE' (expected one of: staged, --all)" >&2; exit 2 ;; esac

all_lines() {
  if [ "$MODE" = "--all" ]; then
    { git ls-files --cached --others --exclude-standard -- '*.java' 2>/dev/null || true; } \
      | { grep -E '(^|/)src/' || true; } \
      | while IFS= read -r f; do if [ -f "$f" ]; then awk -v p="$f" '{ printf "%s:%d: %s\n", p, NR, $0 }' "$f"; fi; done
  else
    git diff --cached -U0 -- '*.java' \
      | awk '/^diff --git /{h=1; next} h && /^\+\+\+ /{f=substr($0,7); next} /^@@/{h=0; next} !h && /^\+/{print f": "substr($0,2)}' \
      | { grep -E '^([^:]*/)?src/' || true; }
  fi
}

# The annotation in any spelling javac accepts: simple, fully qualified, spaced after the @.
SUPPRESS_ANNOTATION='@[[:space:]]*([A-Za-z_$][A-Za-z0-9_$]*[[:space:]]*\.[[:space:]]*)*Suppress(FB)?Warnings'
hits=$(all_lines | grep -E "$SUPPRESS_ANNOTATION"'|\bNOPMD\b|\bNOSONAR\b|CHECKSTYLE[:.]OFF|noinspection' || true)

if [ -n "$hits" ]; then
  echo "  ╳ inline suppression in Java source; refactor or change the severity at project level (rule 15):" >&2
  echo "$hits" | sed 's/^/    /' >&2
  exit 1
fi

# Rule 36: the two orderers in junit-platform.properties are defaults, so one annotation switches
# them off for its class, in silence.
ordered=$(all_lines | { grep -E '^([^:]*/)?src/test/' || true; } \
  | { grep -E '@[[:space:]]*([A-Za-z_$][A-Za-z0-9_$]*[[:space:]]*\.[[:space:]]*)*(TestMethodOrder|TestClassOrder)\b' || true; })
if [ -n "$ordered" ]; then
  echo "  ╳ a test fixes its own order; each test builds what it needs and runs in any order (rule 36):" >&2
  echo "$ordered" | sed 's/^/    /' >&2
  exit 1
fi
echo "  ✓ no inline suppression (rules 15 and 36)"
