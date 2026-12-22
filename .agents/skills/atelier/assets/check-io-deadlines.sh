#!/usr/bin/env bash
#
# Rule 29 tripwire: every outbound call in an infra adapter has a deadline.
#
# Checks files the STAGED DIFF touches under the infra layer; `--all` scans the
# whole layer (adopt-mode audit). Per-call heuristic on the TypeScript side: a
# deadline marker must appear within 8 lines of each call, comment lines
# stripped first, so a `// TODO timeout` cannot satisfy it and a marker on an
# unrelated call elsewhere in the file cannot vouch for this one. The Java side
# stays per-file.
#
#   TS   call markers:     fetch(  |  globalThis.fetch(   (the doctrine's idiom,
#                          references/bun-typescript.md; a member call such as
#                          deps.fetch( is a known gap, name the wrapper instead)
#        deadline markers: AbortSignal.timeout(  |  AbortSignal.any(  |  a signal
#                          on a line naming a timeout or deadline (window below)
#   Java call marker:      HttpClient.new
#        deadline markers: .timeout( | connectTimeout
#
# A tripwire, not a proof: it cannot check the timeout VALUE or SDK clients it
# does not know. Test files are exempt (they call fakes). No inline suppression;
# a file that genuinely delegates its deadline should name the wrapper so a
# marker appears (see skills/atelier/references/reliability.md).

set -euo pipefail

MODE="${1:-staged}"
# An unknown mode is a typo, never the staged default: `--All` passed as an empty staged
# scan until 2026-12-21 (exit 2, the usage error, so CI cannot mistake it for a finding).
case "$MODE" in staged|--all) ;; *) echo "check-io-deadlines: unknown mode '$MODE' (expected one of: staged, --all)" >&2; exit 2 ;; esac

# The source roots: src, and each packages/<app>/src of a workspace (the Next.js layout). Until
# 2026-12-13 every mode read the root src alone, so a monorepo's code was never read.
src_roots() { for r in src packages/*/src; do [ -d "$r" ] && echo "$r"; done; true; }
# The Next.js App Router's app/ (route handlers, server pages) sits beside src/ and is read whole: it
# is where a Next server calls out. Until 2026-12-21 a fetch there was never read.
# The Next client gateway lives in src/lib (nextjs-monorepo.md, client-side data fetching), so
# src/lib is read beside src/infra; a Bun or Java tree has no src/lib and is unaffected.
app_roots() { for r in app packages/*/app; do [ -d "$r" ] && echo "$r"; done; true; }

candidate_files() {
  if [ "$MODE" = "--all" ]; then
    { for r in $(src_roots); do find "$r/infra" "$r/lib" -type f \( -name '*.ts' -o -name '*.tsx' \) 2>/dev/null; done;
      for r in $(app_roots); do find "$r" -type f \( -name '*.ts' -o -name '*.tsx' \) 2>/dev/null; done;
      find src/main/java -type f -name '*.java' -path '*infra*' 2>/dev/null; } || true
  else
    git diff --cached --name-only --diff-filter=ACMR 2>/dev/null \
      | grep -E '^(packages/[^/]+/)?(src/((infra|lib)/.*\.(ts|tsx)|main/java/.*infra.*\.java)|app/.*\.(ts|tsx))$' || true
  fi
}

# Prints the original line number of the first fetch call with no deadline in its
# window, or nothing when every call is covered. Comment lines are dropped first. The
# window runs from 8 lines before the call to 8 after it, cut at the calls on either
# side, so one call's deadline never vouches for its neighbour. A deadline is
# AbortSignal.timeout( or AbortSignal.any(, or a signal (`signal:` or the shorthand
# `{ signal }`) on a line that names a timeout or deadline (a wrapper such as
# `signal: withDeadline(ms)`). Until 2026-12-21 a bare `signal:` passed, so did
# `signal: ctl.signal`, which never fires, and a covered call 8 lines on covered the first.
first_uncovered_fetch() {
  awk '
    /^[[:space:]]*(\/\/|\*|\/\*)/ { next }
    { orig[++n] = NR; line[n] = $0 }
    function is_call(s) { return s ~ /(^|[^A-Za-z_.$])fetch\(/ || s ~ /globalThis\.fetch\(/ }
    function is_deadline(s) {
      if (s ~ /AbortSignal\.(timeout|any)\(/) return 1
      return s ~ /(signal:|[{,][[:space:]]*signal[[:space:]]*[,}])/ && s ~ /[Tt]imeout|[Dd]eadline/
    }
    END {
      prev = 0
      for (i = 1; i <= n; i++) {
        if (!is_call(line[i])) continue
        next_call = n + 1
        for (k = i + 1; k <= n; k++) if (is_call(line[k])) { next_call = k; break }
        lo = i - 8; if (lo <= prev) lo = prev + 1; if (lo < 1) lo = 1
        hi = i + 8; if (hi >= next_call) hi = next_call - 1; if (hi > n) hi = n
        ok = is_deadline(line[i])
        for (j = lo; j <= hi && !ok; j++) if (is_deadline(line[j])) ok = 1
        if (!ok) { print orig[i]; exit }
        prev = i
      }
    }'
}

status=0
while IFS= read -r f; do
  [ -n "$f" ] || continue
  case "$f" in *.test.ts|*.test.tsx|*test-helpers*) continue ;; esac
  # Staged mode reads what will be committed, the index, never the working tree: a
  # deadline added in the editor but left unstaged passed the gate until 2026-09-27.
  if [ "$MODE" = "--all" ]; then
    [ -f "$f" ] || continue
    content=$(cat "$f")
  else
    content=$(git show ":$f")
  fi
  case "$f" in
    *.java)
      if echo "$content" | grep -q 'HttpClient\.new' \
        && ! echo "$content" | grep -qE '\.timeout\(|connectTimeout'; then
        echo "  ╳ $f opens an HttpClient with no timeout (rule 29)" >&2
        status=1
      fi
      ;;
    *)
      uncovered=$(printf '%s\n' "$content" | first_uncovered_fetch)
      if [ -n "$uncovered" ]; then
        echo "  ╳ $f:$uncovered calls fetch with no deadline marker within 8 lines (rule 29)" >&2
        status=1
      fi
      ;;
  esac
done < <(candidate_files)

[ "$status" -eq 0 ] || echo "  fix: AbortSignal.timeout(ms) / client timeouts on every outbound call (references/reliability.md)" >&2
exit "$status"
