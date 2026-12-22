#!/usr/bin/env bash
#
# Rule 27 tripwire: personal data never in URLs, query strings, or log lines.
#
# Checks the STAGED ADDED LINES (like the staged secret scan), so it blocks
# a violation entering history without flooding a brownfield tree. `--all`
# scans the whole tree instead (adopt-mode audit).
#
# What it catches (conservative, concrete patterns only), with NAMES standing
# for email | phone | ssn | token | password | secret | iban | card | dob |
# birthdate | address | first/last/full/display/given/family name | surname,
# matched case-insensitively and with any prefix (userEmail, user_email). A bare
# name counts as its own query key (?name=, ?userName=) or on a person-shaped
# receiver (user.name, customer.getName()), never as a suffix (?filename=). A page
# cursor (?pageToken=, ?nextToken=) is structural and passes:
#   1. A natural identifier as a query parameter:      ?email= / &userPhone= / ?ssn= / &token=
#   2. A natural identifier built into a query via URLSearchParams construction:
#      new URLSearchParams({ email }), on one line or split over four (the incremental
#      .set/.append form stays a review duty;
#      this is URLSearchParams-specific, so a POST body or FormData carrying email is untouched)
#   3. A natural identifier in a logger message, interpolated or concatenated:
#      logger.info(`... ${user.email} ...`), log.warn('for ' + email)   (the redactor
#      covers meta KEYS, not message text). The call is read to its closing paren, so
#      a nested call before the identifier no longer ends it. In a .java file every
#      argument is message text (SLF4J {} and JBoss %s alike): LOG.infof("%s", user.email()).
#      A call split over lines is read too: the call line is joined with up to
#      three following lines before matching (a one-line-only check passed
#      every multi-line logger call; found 2026-09-02).
#   4. Java: @QueryParam("email" | "customerPhone" | ...)
#
# This is a tripwire, not a proof: it cannot see every channel (rule 27 remains
# a review duty; see skills/atelier/references/privacy.md). A hit is a hard stop;
# there is no inline suppression (rule 15). Test files are exempt.

set -euo pipefail

MODE="${1:-staged}"
# An unknown mode is a typo, never the staged default: `--All` passed as an empty staged
# scan until 2026-12-21 (exit 2, the usage error, so CI cannot mistake it for a finding).
case "$MODE" in staged|--all) ;; *) echo "check-pii-channels: unknown mode '$MODE' (expected one of: staged, --all)" >&2; exit 2 ;; esac

# One stream of `path: content` lines: the staged added lines, or every line of
# every source file under --all. The patterns then run in a single awk pass.
# The source roots: src, and each packages/<app>/src of a workspace (the Next.js layout). Until
# 2026-12-13 every mode read the root src alone, so a monorepo's code was never read.
# The Next.js App Router keeps route handlers and server pages in app/ beside src/ (nextjs-monorepo.md),
# so app and packages/<app>/app are roots too: until 2026-12-21 a handler there was never read.
src_roots() { for r in src packages/*/src app packages/*/app; do [ -d "$r" ] && echo "$r"; done; true; }

all_lines() {
  if [ "$MODE" = "--all" ]; then
    # no source root is nothing to read: under pipefail a failing find exited the guard 1 with no
    # message until 2026-12-13. Never call find with no root, which would read the whole tree.
    local roots; roots=$(src_roots); [ -n "$roots" ] || return 0
    # shellcheck disable=SC2086 # the roots hold no space: src and packages/<app>/src
    { find $roots -type f \( -name '*.ts' -o -name '*.tsx' -o -name '*.java' \) 2>/dev/null || true; } \
      | { grep -v -E '\.test\.(ts|tsx)|test-helpers/|src/test/' || true; } \
      | while IFS= read -r f; do awk -v p="$f" '{ print p ": " $0 }' "$f"; done
  else
    git diff --cached -U0 -- 'src/' 'packages/*/src/*' 'app/' 'packages/*/app/*' \
      | awk '/^diff --git /{h=1; next} h && /^\+\+\+ /{f=substr($0,7); next} /^@@/{h=0; next} !h && /^\+/{print f": "substr($0,2)}' \
      | grep -v -E '^[^:]*(\.test\.(ts|tsx)|test-helpers/|src/test/)' || true
  fi
}

# The patterns live inside the awk program as literals: `awk -v` rewrites
# backslash escapes (BSD awk turns \( into a bare paren), which silently
# breaks a regex passed that way. Lines are lowercased before matching.
hits=$(all_lines | awk '
  # camelCase split into words, then lowercased: userEmail is user_email, discard stays one word
  function words(s,   out, i, c, p) {
    out = ""; p = ""
    for (i = 1; i <= length(s); i++) {
      c = substr(s, i, 1)
      if (c ~ /[A-Z]/ && p ~ /[a-z0-9]/) out = out "_"
      out = out c; p = c
    }
    return tolower(out)
  }
  { line[++n] = $0; file[n] = $0; sub(/: .*$/, "", file[n]) }
  END {
    # a person name: the compound field names anywhere, a bare name only as its own
    # query key or on a person-shaped receiver (filename, hostname, queue.name pass)
    names = "(email|phone|ssn|token|password|secret|iban|card|dob|birthdate|address|first_?name|last_?name|full_?name|display_?name|given_?name|family_?name|surname)"
    person = "(user|customer|person|patient|member|owner|contact|employee|account|profile|subject)[a-z_]*(\\(\\))?\\.(get)?name"
    # a query key is read as words, the name its last word: ?userEmail= and ?user_email= hit,
    # ?discard= (card) passed only from 2026-12-21
    query = "[?&]([a-z0-9_]*_)?" names "="
    qname = "[?&](user_?|customer_?|person_?|contact_?)?name="
    params = "urlsearchparams\\([^)]*(" names "|[{ ,]name[ ,:}])"
    javaq = "@queryparam\\(\"[a-z_]*(" names "|name)\""
    # the identifier ends at the name: emailsSent, addresses.size() and rotatedTokens are counts
    # and collections, not personal data (false alarms of the 2026-12-20 draft)
    pii = "(" names "|" person ")([^a-z0-9_]|$)"
    interp = "\\$\\{[^}]*" pii
    concat = "(\\+[ ]*[a-z_.()]*" pii "|" pii "[a-z_.()]*[ ]*\\+)"
    logcall = "(^|[^a-z_])(logger|log)\\.(trace|debug|info|warn|warning|error|fatal)[a-z]*\\("
    for (i = 1; i <= n; i++) {
      low = tolower(line[i])
      # a page cursor is structural (references/privacy.md): pageToken, nextToken, continuationToken
      gsub(/(page|next|continuation|cursor|resume|sync)_?token/, "page_cursor", low)
      w = words(line[i]); gsub(/(page|next|continuation|cursor|resume|sync)_?token/, "page_cursor", w)
      if (w ~ query || w ~ qname || low ~ javaq) { print line[i]; continue }
      if (low !~ logcall && low !~ /urlsearchparams\(/) continue
      # a call split over lines: the call line joined with up to three that follow
      joined = low
      for (k = i + 1; k <= i + 3 && k <= n && file[k] == file[i]; k++) joined = joined " " tolower(line[k])
      if (joined ~ params) { print line[i]; continue }
      if (low !~ logcall) continue
      # the call itself, by paren depth: a nested call no longer ends it (found 2026-12-20)
      match(joined, logcall); s = RSTART + RLENGTH - 1; d = 0; call = ""
      for (c = s; c <= length(joined); c++) {
        ch = substr(joined, c, 1); call = call ch
        if (ch == "(") d++
        if (ch == ")" && --d == 0) break
      }
      if (call ~ interp) { print line[i]; continue }
      # string literals out, so a word in the text is never an identifier
      gsub(/"([^"\\]|\\.)*"/, "\"\"", call); gsub(/\047([^\047\\]|\\.)*\047/, "\"\"", call)
      if (call ~ concat) { print line[i]; continue }
      # Java has no meta map the redactor reads: every argument is message text
      if (file[i] ~ /\.java$/ && call ~ pii) print line[i]
    }
  }')

if [ -n "$hits" ]; then
  echo "  ╳ personal data in a URL, query string, or log message (rule 27):" >&2
  echo "$hits" | sed 's/^/    /' >&2
  echo "  fix: send personal data in a POST body; log opaque ids only (references/privacy.md)" >&2
  exit 1
fi
exit 0
