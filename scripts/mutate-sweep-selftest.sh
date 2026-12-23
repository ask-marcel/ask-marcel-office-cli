#!/usr/bin/env bash
#
# Proves scripts/mutate-sweep.sh: the shards together mutate each file of the
# scope once and nothing else, a file below the break score fails the run and
# is named, and a Stryker that crashes cannot pass. It works in a throwaway
# repo, with a fake `bunx` in the place of Stryker.
#
# Run: bash scripts/mutate-sweep-selftest.sh

set -euo pipefail

# A hook or an alias hands git its repository (GIT_DIR and the rest); the self-test must never act on it.
unset $(git rev-parse --local-env-vars)

here=$(cd "$(dirname "$0")" && pwd)
failures=0
work=$(mktemp -d "${TMPDIR:-/tmp}/mutate-sweep-selftest.XXXXXX")
trap 'rm -rf "$work"' EXIT

mkdir -p "$work/bin"
# One mutant for each file: survived in the file that WEAK names, else killed. CRASH: no report.
cat > "$work/bin/bunx" <<'FAKE'
#!/usr/bin/env bash
if [ -n "${CRASH:-}" ]; then exit 134; fi
while [ $# -gt 0 ]; do if [ "$1" = --mutate ]; then mutate=$2; fi; shift; done
echo "$mutate" | tr ',' '\n' >> "$MUTATED"
mkdir -p reports/mutation
files=""
for f in $(echo "$mutate" | tr ',' ' '); do
  status=Killed
  if [ "$f" = "${WEAK:-}" ]; then status=Survived; fi
  files="${files:+$files,}\"$f\":{\"mutants\":[{\"status\":\"$status\"}]}"
done
printf '{"thresholds":{"break":90},"config":{"mutate":"%s"},"files":{%s}}\n' "$mutate" "$files" > reports/mutation/mutation.json
if [ -n "${WEAK:-}" ]; then exit 1; fi
FAKE
chmod +x "$work/bin/bunx"

expect() {
  if [ "$2" = "$3" ]; then
    echo "  ok    $1"
  else
    echo "  FAIL  $1"
    echo "        want: [$2]"
    echo "        got:  [$3]"
    failures=$((failures + 1))
  fi
}

git init -q "$work/repo"
cd "$work/repo"
mkdir -p read/src/domain read/src/use-cases/ports read/src/infra write/src/domain
for f in read/src/domain/a.ts read/src/domain/a.test.ts read/src/domain/b.ts read/src/use-cases/c.ts read/src/use-cases/ports/p.ts read/src/infra/i.ts write/src/domain/w.ts; do echo 'export {};' > "$f"; done
git add -A
cd read

sweep() { env -u GITHUB_ACTIONS PATH="$work/bin:$PATH" MUTATED="$work/mutated" "$@" bash "$here/mutate-sweep.sh" > "$work/out" 2>&1 && echo 0 || echo $?; }

codes=""
for shard in 0 1 2 3; do codes="$codes$(sweep SHARD_INDEX=$shard SHARD_COUNT=4)"; done
expect "four shards of three files all pass" 0000 "$codes"
expect "the shards mutate each file of the folder's scope one time" "src/domain/a.ts src/domain/b.ts src/use-cases/c.ts" "$(sort "$work/mutated" | paste -sd' ' -)"

expect "a file below the break score fails the run" 1 "$(sweep WEAK=src/domain/b.ts GITHUB_ACTIONS=true GITHUB_STEP_SUMMARY="$work/summary")"
expect "the run names that file, with its folder, and no other" "::error title=mutation score::read/src/domain/b.ts  score=0.00  required=90" "$(grep '^::error' "$work/out")"
expect "the summary names it too" "- read/src/domain/b.ts  score=0.00  required=90" "$(cat "$work/summary")"

expect "a crash of Stryker fails, also beside the report of an earlier run" 1 "$(sweep CRASH=1 GITHUB_ACTIONS=true)"
expect "the run says that there is no report" "::error title=mutation score::read/ the sweep gave no report: read the log of this job" "$(grep '^::error' "$work/out")"

cd ../write/src
expect "a folder with no scope fails: it must not pass as a clean sweep" 1 "$(sweep SHARD_INDEX=0 SHARD_COUNT=1)"

if [ "$failures" -gt 0 ]; then
  echo "mutate-sweep selftest: $failures failure(s)"
  exit 1
fi
echo "mutate-sweep selftest: OK"
