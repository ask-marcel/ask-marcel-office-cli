#!/usr/bin/env bun
/*
 * Per-tier coverage gate for atelier Clean Architecture.
 *
 * Runs `bun test --coverage`, parses the text report, and enforces a
 * different threshold for each source tier (domain, use-cases, infra,
 * composition, presenter). Exits non-zero on any violation.
 *
 * Exit codes:
 *   0  every non-skipped file meets its tier's threshold
 *   1  at least one file is below gate, a file matches no tier, or `bun test`
 *      failed
 *   2  no --preload was given
 *
 *   --selftest  proves the gate rejects a file below its threshold and a file
 *               outside every tier, without running the suite (rule 15.10: a
 *               gate only ever seen green is a hypothesis)
 *   --preload <path>  the coverage preload to run with the suite (required).
 *               Each workspace folder runs this script with the folder as its
 *               working directory and passes the shared
 *               ../scripts/coverage-preload-tiers.ts.
 *
 * A file that matches no tier and no skip rule is a violation, not a pass.
 * Tiers are path prefixes, so moving sources (the package split moves
 * `src/` into per-package folders) would otherwise drop every moved file from
 * the gate while it kept printing "all files meet their tier gate".
 *
 * Tune per-project by editing COVERAGE_RULES and SKIPPED below.
 *
 * IMPORTANT: bunfig.toml MUST NOT set a global `coverageThreshold` when
 * this script owns enforcement. The global threshold would make
 * `bun test --coverage` exit non-zero before the script can parse,
 * and the per-file violation breakdown never prints. See
 * skills/atelier/references/workflow.md.
 */

type Tier = {
  readonly name: string;
  readonly prefix: string;
  readonly threshold: number;
};

type SkipRule = {
  readonly name: string;
  readonly match: (path: string) => boolean;
};

const COVERAGE_RULES: ReadonlyArray<Tier> = [
  { name: 'domain', prefix: 'src/domain/', threshold: 100 },
  { name: 'use-cases', prefix: 'src/use-cases/', threshold: 100 },
  { name: 'infra', prefix: 'src/infra/', threshold: 100 },
  { name: 'composition', prefix: 'src/composition/', threshold: 100 },
  { name: 'presenter', prefix: 'src/presenter/', threshold: 100 },
];

const TEST_PRELOADS: ReadonlyArray<string> = ['../scripts/no-network-preload.ts', '../scripts/no-token-preload.ts', '../scripts/coverage-preload-tiers.ts'];

const SKIPPED: ReadonlyArray<SkipRule> = [
  { name: 'test-helpers', match: (p) => p.startsWith('src/test-helpers/') },
  // src/bin.ts and the three bins that call it are the entries of the facade (cli/, ADR 0005).
  { name: 'entry point', match: (p) => ['src/main.ts', 'src/token.ts', 'src/bin.ts', 'src/auth.ts', 'src/read.ts', 'src/write.ts'].includes(p) },
  // production-wiring: a one-line dynamic-import boundary to the `playwright`
  // runtime dep. Cannot be unit-tested without launching a real browser.
  // Documented at the top of the file itself.
  { name: 'production-wiring', match: (p) => p === 'src/infra/playwright-loader.ts' },
  // public library barrel: re-exports only — no executable logic to cover.
  { name: 'library barrel', match: (p) => p === 'src/index.ts' },
  // the coverage, no-network and no-token preloads: test plumbing that loads with the suite.
  // Named exactly, so any other non-src row still surfaces as a file with no tier.
  // Each workspace folder loads the shared preloads, one level up.
  { name: 'test preloads', match: (p) => TEST_PRELOADS.includes(p) },
  // core's own sources, as auth, read and write load them: core/ holds them to
  // its tiers in its own run (package split, D7).
  { name: 'core, gated in core/', match: (p) => p.startsWith('../core/src/') },
];
// NOTE: src/composition/build-deps.ts USED to be skipped here. It is now
// fully unit-testable via the optional `BuildDepsConfig` argument pattern
// (token store path + logger injectable, sensible defaults preserve prod
// behaviour). See references/architecture.md and references/workflow.md.

type FileRow = {
  readonly path: string;
  readonly funcs: number;
  readonly lines: number;
};

type Violation = {
  readonly file: FileRow;
  readonly tier: string;
  readonly threshold: number;
  readonly metric: 'funcs' | 'lines' | 'no tier';
  readonly actual: number;
};

const isSkipped = (path: string): boolean => SKIPPED.some((s) => s.match(path));

const findTier = (path: string): Tier | undefined => COVERAGE_RULES.find((t) => path.startsWith(t.prefix));

const parseRow = (line: string): FileRow | undefined => {
  const parts = line.split('|').map((c) => c.trim());
  if (parts.length < 3) return undefined;
  const layouts: ReadonlyArray<{ path: number; funcs: number; lines: number }> = [
    { path: 0, funcs: 1, lines: 2 },
    { path: 1, funcs: 2, lines: 3 },
  ];
  for (const layout of layouts) {
    const path = parts[layout.path];
    if (!path) continue;
    if (path === 'File' || path === 'All files' || path.startsWith('-')) continue;
    // Every source extension Bun can report, so a non-TS source in a tier is
    // classified like any other file rather than dropped before the check.
    if (!/\.(c|m)?[jt]sx?$/.test(path)) continue;
    const funcs = Number.parseFloat(parts[layout.funcs] ?? '');
    const lines = Number.parseFloat(parts[layout.lines] ?? '');
    if (Number.isNaN(funcs) || Number.isNaN(lines)) continue;
    // Bun prints `src\infra\a.ts` on Windows; the tiers and the skip rules read forward slashes.
    const slashed = path.replaceAll('\\', '/');
    const normalised = slashed.startsWith('./') ? slashed.slice(2) : slashed;
    return { path: normalised, funcs, lines };
  }
  return undefined;
};

// The folder passes its coverage preload HERE (`--preload
// ../scripts/coverage-preload-tiers.ts`) rather than wiring it via
// `bunfig.toml`'s `[test] preload = [...]`. The preload imports every tier
// file of the folder (so they show up in the coverage table at 0% if
// untested), and with them the heavy third-party SDKs that the infra adapters
// wrap, which add 1-2s to every plain `bun test` run. Loading the preload only
// when computing coverage keeps the inner-loop tests fast without losing the
// gate.
const preloadArg = (): string | undefined => {
  const at = process.argv.indexOf('--preload');
  const value = at === -1 ? undefined : process.argv[at + 1];
  return value === undefined || value === '' || value.startsWith('--') ? undefined : value;
};

const runTestsWithCoverage = async (preload: string): Promise<{ readonly status: number; readonly output: string }> => {
  const proc = Bun.spawn(
    ['bun', 'test', '--coverage', '--preload', preload],
    { stdout: 'pipe', stderr: 'pipe' }
  );
  const [stdoutText, stderrText] = await Promise.all([
    new Response(proc.stdout).text(),
    new Response(proc.stderr).text(),
  ]);
  process.stdout.write(stdoutText);
  process.stderr.write(stderrText);
  const status = await proc.exited;
  return { status, output: `${stdoutText}\n${stderrText}` };
};

const worstBy = (rows: ReadonlyArray<FileRow>, metric: 'funcs' | 'lines'): FileRow | undefined => {
  const [first, ...rest] = rows;
  if (!first) return undefined;
  return rest.reduce((w, r) => (r[metric] < w[metric] ? r : w), first);
};

const printTierSummary = (rows: ReadonlyArray<FileRow>): void => {
  console.log('\ncoverage: tier summary (worst funcs / worst lines):');
  for (const tier of COVERAGE_RULES) {
    const inTier = rows.filter((r) => !isSkipped(r.path) && r.path.startsWith(tier.prefix));
    if (inTier.length === 0) {
      console.log(`  ${tier.name.padEnd(12)} (>= ${tier.threshold}%)  no files`);
      continue;
    }
    const worstFuncs = worstBy(inTier, 'funcs');
    const worstLines = worstBy(inTier, 'lines');
    if (!worstFuncs || !worstLines) continue;
    console.log(
      `  ${tier.name.padEnd(12)} (>= ${tier.threshold}%)  funcs: ${worstFuncs.funcs.toFixed(1)}% (${worstFuncs.path})  lines: ${worstLines.lines.toFixed(1)}% (${worstLines.path})`
    );
  }
};

const collectViolations = (rows: ReadonlyArray<FileRow>): ReadonlyArray<Violation> => {
  const violations: Violation[] = [];
  for (const row of rows) {
    if (isSkipped(row.path)) continue;
    const tier = findTier(row.path);
    if (!tier) {
      violations.push({ file: row, tier: 'none', threshold: 0, metric: 'no tier', actual: 0 });
      continue;
    }
    if (row.funcs < tier.threshold) {
      violations.push({ file: row, tier: tier.name, threshold: tier.threshold, metric: 'funcs', actual: row.funcs });
    }
    if (row.lines < tier.threshold) {
      violations.push({ file: row, tier: tier.name, threshold: tier.threshold, metric: 'lines', actual: row.lines });
    }
  }
  return violations;
};

const printViolations = (violations: ReadonlyArray<Violation>): void => {
  console.error('\ncoverage: per-file gate violations:');
  for (const v of violations) {
    if (v.metric === 'no tier') {
      console.error(`  ${v.file.path}  matches no tier: add it to COVERAGE_RULES or SKIPPED, it is otherwise unchecked`);
      continue;
    }
    console.error(
      `  ${v.file.path}  [${v.tier}]  ${v.metric}=${v.actual.toFixed(1)}%  required=${v.threshold}%`
    );
  }
  const word = violations.length === 1 ? 'violation' : 'violations';
  console.error(
    `\ncoverage: ${violations.length} ${word}. Add tests, or restructure to remove unreachable branches — never lower the threshold.`
  );
};

const parseReport = (output: string): ReadonlyArray<FileRow> =>
  output
    .split('\n')
    .map(parseRow)
    .filter((r): r is FileRow => r !== undefined);

// A canned report in Bun's text layout, run through the same parse and check
// as a real run. Each case must produce exactly the violations listed.
const SELFTEST_HEADER = [
  '----------------------------------|---------|---------|-------------------',
  'File                              | % Funcs | % Lines | Uncovered Line #s',
  '----------------------------------|---------|---------|-------------------',
  'All files                         |   99.00 |   99.00 |',
  ' ../scripts/no-network-preload.ts |   50.00 |   50.00 | 25-30',
  ' ../scripts/coverage-preload-tiers.ts |  100.00 |  100.00 | ',
  ' src/main.ts                      |    0.00 |    0.00 | 1-9',
];
const SELFTEST_CASES: ReadonlyArray<{ readonly name: string; readonly row: string; readonly expected: number }> = [
  { name: 'a clean table', row: ' ./src/domain/a.ts               |  100.00 |  100.00 | ', expected: 0 },
  { name: 'a file below on funcs', row: ' src/use-cases/b.ts               |   99.00 |  100.00 | ', expected: 1 },
  { name: 'a file below on lines', row: ' src/infra/c.ts                   |  100.00 |   99.00 | 7', expected: 1 },
  { name: 'a file outside every tier', row: ' read/src/domain/a.ts             |  100.00 |  100.00 | ', expected: 1 },
  { name: 'a core source as a package loads it', row: ' ../core/src/infra/d.ts           |   50.00 |   50.00 | 3', expected: 0 },
  { name: 'a root preload, which no folder loads', row: ' scripts/no-network-preload.ts    |  100.00 |  100.00 | ', expected: 1 },
  { name: 'another file of core/', row: ' core/scripts/e.ts                |  100.00 |  100.00 | ', expected: 1 },
  { name: 'a source of another package', row: ' ../read/src/domain/a.ts          |  100.00 |  100.00 | ', expected: 1 },
  { name: 'a root script other than the preloads', row: ' ../scripts/gen-docs.ts           |  100.00 |  100.00 | ', expected: 1 },
  { name: 'a JavaScript file outside every tier', row: ' src/legacy.js                    |  100.00 |  100.00 | ', expected: 1 },
  // Bun prints backslashes on Windows: the same rules must apply to those rows.
  { name: 'a Windows path in a tier', row: ' src\\domain\\a.ts                 |  100.00 |  100.00 | ', expected: 0 },
  { name: 'a Windows path below on lines', row: ' src\\infra\\c.ts                  |  100.00 |   99.00 | 7', expected: 1 },
  { name: 'a Windows path of a preload', row: ' ..\\scripts\\no-network-preload.ts |   50.00 |   50.00 | 25-30', expected: 0 },
  { name: 'a Windows path of a core source', row: ' ..\\core\\src\\infra\\d.ts          |   50.00 |   50.00 | 3', expected: 0 },
  { name: 'a Windows path outside every tier', row: ' read\\src\\domain\\a.ts            |  100.00 |  100.00 | ', expected: 1 },
];

const runSelftest = (): number => {
  const wrong = SELFTEST_CASES.filter((c) => collectViolations(parseReport([...SELFTEST_HEADER, c.row].join('\n'))).length !== c.expected);
  for (const c of wrong) console.error(`coverage: SELFTEST FAILED, ${c.name} did not produce ${c.expected} violation(s)`);
  if (wrong.length > 0) return 1;
  console.log('coverage: selftest passed (below on funcs, below on lines, and outside every tier are rejected; a clean table passes).');
  return 0;
};

const main = async (): Promise<number> => {
  if (process.argv.includes('--selftest')) return runSelftest();
  const preload = preloadArg();
  if (preload === undefined) {
    console.error('coverage: usage: bun run ../scripts/check-coverage.ts --preload <preload>, from a workspace folder');
    return 2;
  }
  const { status, output } = await runTestsWithCoverage(preload);
  if (status !== 0) {
    console.error('\ncoverage: `bun test --coverage` exited non-zero; fix test failures first.');
    return status;
  }
  const rows = parseReport(output);
  if (rows.filter((r) => !isSkipped(r.path)).length === 0) {
    console.error('\ncoverage: no checked file rows in the coverage report. Check that `bun test --coverage` is producing a text table.');
    return 1;
  }
  printTierSummary(rows);
  const violations = collectViolations(rows);
  if (violations.length === 0) {
    console.log('\ncoverage: all files meet their tier gate.');
    return 0;
  }
  printViolations(violations);
  return 1;
};

process.exit(await main());
