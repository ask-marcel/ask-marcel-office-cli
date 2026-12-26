#!/usr/bin/env bash
#
# The full mutation sweep of one workspace folder, or of one shard of it
# (SHARD_INDEX and SHARD_COUNT, see scope_shard in mutation-scope.sh). Run it
# from the folder: `bun run mutate:sweep`. .github/workflows/mutation.yml runs
# it for each folder when somebody starts it.
#
# mutate:changed sees only the files that a pull request changes. A test that
# goes weak for another file, or a file that was weak before the gate came,
# shows up only here.
#
# Each file is held to the break score by itself (check-mutation-score.ts). On
# GitHub Actions each file below it is an error on the page of the run, and a
# line in its summary.

set -euo pipefail

here=$(cd "$(dirname "$0")" && pwd)
# shellcheck source=scripts/mutation-scope.sh
. "$here/mutation-scope.sh"

folder=$(git rev-parse --show-prefix)
all=$(git -C "$(scope_toplevel)" ls-files | scope_filter)
if [ -z "$all" ]; then
  echo "mutate:sweep: ${folder:-this folder} has no file in the mutation scope" >&2
  exit 1
fi
files=$(echo "$all" | scope_shard)
if [ -z "$files" ]; then
  echo "mutate:sweep: no file for this shard"
  exit 0
fi
echo "mutate:sweep: $(echo "$files" | wc -l | tr -d ' ') file(s) of ${folder}"

# An old report must not pass for this run, and an old incremental file must
# not add its results.
rm -f reports/mutation/mutation.json
incremental_dir=$(mktemp -d "${TMPDIR:-/tmp}/stryker-inc.XXXXXX")
trap 'rm -rf "$incremental_dir"' EXIT

# Stryker fails on the score of the whole shard. The per-file check below
# decides, so it must run also then. A crash leaves no report, and the check
# fails without one.
bunx stryker run --incrementalFile "$incremental_dir/incremental.json" --reporters clear-text,progress,json --mutate "$(echo "$files" | paste -sd, -)" ||
  echo "mutate:sweep: stryker ended with exit $?"

set --
while IFS= read -r f; do set -- "$@" "$f"; done <<<"$files"
result=0
bun run "$here/check-mutation-score.ts" "$@" 2> "$incremental_dir/errors" || result=$?
cat "$incremental_dir/errors" >&2
if [ "$result" -ne 0 ] && [ -n "${GITHUB_ACTIONS:-}" ]; then
  weak=$(sed -n -E "s#^  (src/.*)#${folder}\1#p" "$incremental_dir/errors")
  if [ -z "$weak" ]; then weak="${folder} the sweep gave no report: read the log of this job"; fi
  while IFS= read -r line; do
    echo "::error title=mutation score::${line}"
    echo "- ${line}" >> "${GITHUB_STEP_SUMMARY:-/dev/null}"
  done <<<"$weak"
fi
exit "$result"
