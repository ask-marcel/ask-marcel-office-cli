#!/usr/bin/env bun
/*
 * Dependabot proposes, a person lands (CONTRIBUTING.md, Landing a branch).
 *
 * .github/dependabot.yml asks for the updates of the Bun packages and of the pinned GitHub Actions.
 * Each Dependabot branch lives in this repository, so land.yml would merge its pull request as soon
 * as CI is green. The owner reads and merges each one by hand, so the land job skips a head branch
 * that starts with `dependabot/`. This check holds both halves: the file names both ecosystems at
 * the root, each with a commit prefix that the commit-msg hook accepts, and the `if:` of the land
 * job has the skip as one of its `&&` terms (an `||` would let the skip be passed by).
 *
 *   --selftest  proves a missing file, a missing ecosystem, a prefix the hook refuses, a land job
 *               with no skip and a skip joined by `||` are rejected, and a right pair passes
 *               (rule 15.10).
 *
 * Exit codes: 0 both halves hold; 1 one does not.
 */

type Update = { readonly 'package-ecosystem'?: unknown; readonly directory?: unknown; readonly 'commit-message'?: { readonly prefix?: unknown } };
type Dependabot = { readonly version?: unknown; readonly updates?: ReadonlyArray<Update> };
type Workflow = { readonly jobs?: Readonly<Record<string, { readonly if?: unknown }>> };

const DEPENDABOT = '.github/dependabot.yml';
const LAND = '.github/workflows/land.yml';
const ECOSYSTEMS = ['bun', 'github-actions'];
const SKIP = "!startsWith(github.event.workflow_run.head_branch, 'dependabot/')";
// The grammar of .githooks/commit-msg, for a prefix that Dependabot ends with a colon and a subject.
const PREFIX = /^(feat|fix|docs|style|refactor|perf|test|build|ci|chore|revert)(\([a-z0-9._/-]+\))?!?$/;

const updateProblems = (file: Dependabot | undefined): ReadonlyArray<string> => {
  if (file === undefined) return [`${DEPENDABOT} is missing`];
  const updates = file.updates ?? [];
  return [
    ...(file.version === 2 ? [] : [`${DEPENDABOT} has version ${String(file.version)}, not 2`]),
    ...ECOSYSTEMS.filter((name) => !updates.some((u) => u['package-ecosystem'] === name && u.directory === '/')).map((name) => `${DEPENDABOT} has no ${name} update at /`),
    ...updates
      .filter((u) => typeof u['commit-message']?.prefix !== 'string' || !PREFIX.test(u['commit-message'].prefix))
      .map((u) => `${DEPENDABOT}: the ${String(u['package-ecosystem'])} update has the commit prefix ${String(u['commit-message']?.prefix)}, which the commit-msg hook refuses`),
  ];
};

const landProblems = (land: Workflow): ReadonlyArray<string> => {
  const condition = land.jobs?.['land']?.if;
  if (typeof condition !== 'string') return [`${LAND} has no if: on its land job`];
  const terms = condition.split('&&').map((term) => term.trim());
  return [
    ...(terms.includes(SKIP) ? [] : [`${LAND}: the if: of the land job lacks the term ${SKIP}, so a Dependabot pull request lands by itself`]),
    ...(condition.includes('||') ? [`${LAND}: the if: of the land job holds ||, so the Dependabot skip can be passed by`] : []),
  ];
};

const selftest = (): number => {
  const good: Dependabot = {
    version: 2,
    updates: [
      { 'package-ecosystem': 'bun', directory: '/', 'commit-message': { prefix: 'chore(deps)' } },
      { 'package-ecosystem': 'github-actions', directory: '/', 'commit-message': { prefix: 'ci(deps)' } },
    ],
  };
  const base = "github.event.workflow_run.conclusion == 'success' && vars.LAND_ON_GREEN != 'off'";
  const land = (condition: string): Workflow => ({ jobs: { land: { if: condition } } });
  const cases = [
    { name: 'a right pair', found: [...updateProblems(good), ...landProblems(land(`${base} && ${SKIP}`))].length, expected: 0 },
    { name: 'no dependabot file', found: updateProblems(undefined).length, expected: 1 },
    { name: 'no github-actions update', found: updateProblems({ ...good, updates: good.updates?.slice(0, 1) }).length, expected: 1 },
    { name: 'the bun update in a folder', found: updateProblems({ ...good, updates: [{ ...good.updates![0]!, directory: '/read' }, good.updates![1]!] }).length, expected: 1 },
    { name: 'a prefix the hook refuses', found: updateProblems({ ...good, updates: [{ ...good.updates![0]!, 'commit-message': { prefix: 'deps' } }, good.updates![1]!] }).length, expected: 1 },
    { name: 'a land job with no skip', found: landProblems(land(base)).length, expected: 1 },
    { name: 'a skip joined by ||', found: landProblems(land(`${base} || ${SKIP}`)).length, expected: 2 },
  ];
  const wrong = cases.filter((c) => c.found !== c.expected);
  for (const c of wrong) process.stderr.write(`check-dependabot: SELFTEST FAILED, ${c.name} gave ${c.found} problem(s), expected ${c.expected}\n`);
  if (wrong.length === 0)
    process.stdout.write(
      'check-dependabot: selftest passed (a missing file, a missing ecosystem, an ecosystem in a folder, a prefix the hook refuses, a land job with no skip and a skip joined by || are rejected; a right pair passes).\n'
    );
  return wrong.length === 0 ? 0 : 1;
};

const main = async (): Promise<number> => {
  if (process.argv.includes('--selftest')) return selftest();
  const dependabot = Bun.file(DEPENDABOT);
  const file = (await dependabot.exists()) ? (Bun.YAML.parse(await dependabot.text()) as Dependabot) : undefined;
  const found = [...updateProblems(file), ...landProblems(Bun.YAML.parse(await Bun.file(LAND).text()) as Workflow)];
  for (const problem of found) process.stderr.write(`check-dependabot: ${problem}\n`);
  if (found.length > 0) return 1;
  process.stdout.write(`check-dependabot: ${DEPENDABOT} names ${ECOSYSTEMS.join(' and ')}, and the land job skips a dependabot/ head branch.\n`);
  return 0;
};

process.exit(await main());
