#!/usr/bin/env bun
/*
 * Every action of every workflow is pinned at a full commit SHA (CONTRIBUTING.md, CI).
 *
 * A tag or a branch of an action can move: the next run of the job then runs other code, with
 * the token of the job. land.yml has a job that can write to the contents and the pull requests.
 * A full commit SHA cannot move. So each `uses:` of each file in .github/workflows/ must be
 * `owner/repo[/path]@<40 hex>`, with the release in a comment after it (`# v4.2.2`). A local
 * action (`./path`) is code of this repository, and passes.
 *
 *   --selftest  proves a tag pin, a branch pin, a short SHA and a folder with no workflow are
 *               rejected, and a full SHA and a local action pass (rule 15.10).
 *
 * Exit codes: 0 every `uses:` is pinned at a full commit SHA or is local; 1 one is not.
 */

type Step = { readonly uses?: unknown };
type Job = { readonly uses?: unknown; readonly steps?: ReadonlyArray<Step> };
type Workflow = { readonly jobs?: Readonly<Record<string, Job>> };

const DIR = '.github/workflows';

// The `uses:` values of a workflow, each with the place it comes from.
const usesOf = (file: string, workflow: Workflow): ReadonlyArray<{ readonly where: string; readonly uses: unknown }> =>
  Object.entries(workflow.jobs ?? {}).flatMap(([id, job]) => [
    ...(job.uses === undefined ? [] : [{ where: `${file} job ${id}`, uses: job.uses }]),
    ...(job.steps ?? []).flatMap((step, index) => (step.uses === undefined ? [] : [{ where: `${file} job ${id} step ${index + 1}`, uses: step.uses }])),
  ]);

// owner/repo, an optional path, then @ and a full commit SHA; or a local action of this repository.
const FULL_SHA = /^[\w.-]+\/[\w.-]+(\/[\w./-]+)?@[0-9a-f]{40}$/;
const pinned = (uses: unknown): boolean => typeof uses === 'string' && (uses.startsWith('./') || FULL_SHA.test(uses));

const problems = (workflows: ReadonlyArray<readonly [string, Workflow]>): ReadonlyArray<string> => [
  ...(workflows.length === 0 ? [`${DIR} holds no workflow file, so this check reads nothing`] : []),
  ...workflows
    .flatMap(([file, workflow]) => usesOf(file, workflow))
    .filter(({ uses }) => !pinned(uses))
    .map(({ where, uses }) => `${where}: uses ${String(uses)}, not owner/repo@<40 hex> (a tag or a branch can move)`),
];

const selftest = (): number => {
  const sha = '11bd71901bbe5b1630ceea73d27597364c9af683';
  const one = (uses: string): ReadonlyArray<readonly [string, Workflow]> => [['ci.yml', { jobs: { gates: { steps: [{ uses: './.github/actions/setup' }, { uses }] } } }]];
  const cases = [
    { name: 'a full SHA', found: problems(one(`actions/checkout@${sha}`)).length, expected: 0 },
    { name: 'a full SHA of an action in a subfolder', found: problems(one(`github/codeql-action/init@${sha}`)).length, expected: 0 },
    { name: 'a local action', found: problems(one('./.github/actions/build')).length, expected: 0 },
    { name: 'a tag pin', found: problems(one('actions/checkout@v4')).length, expected: 1 },
    { name: 'a branch pin', found: problems(one('oven-sh/setup-bun@main')).length, expected: 1 },
    { name: 'a short SHA', found: problems(one(`actions/checkout@${sha.slice(0, 7)}`)).length, expected: 1 },
    { name: 'no ref at all', found: problems(one('actions/checkout')).length, expected: 1 },
    { name: 'a reusable workflow at a tag', found: problems([['land.yml', { jobs: { land: { uses: 'octo/flows/.github/workflows/land.yml@v1' } } }]]).length, expected: 1 },
    { name: 'a folder with no workflow', found: problems([]).length, expected: 1 },
  ];
  const wrong = cases.filter((c) => c.found !== c.expected);
  for (const c of wrong) process.stderr.write(`check-action-pins: SELFTEST FAILED, ${c.name} gave ${c.found} problem(s), expected ${c.expected}\n`);
  if (wrong.length === 0)
    process.stdout.write(
      'check-action-pins: selftest passed (a tag pin, a branch pin, a short SHA, no ref, a reusable workflow at a tag and a folder with no workflow are rejected; a full SHA and a local action pass).\n'
    );
  return wrong.length === 0 ? 0 : 1;
};

const main = async (): Promise<number> => {
  if (process.argv.includes('--selftest')) return selftest();
  const files = [...new Bun.Glob('*.{yml,yaml}').scanSync(DIR)].sort();
  const workflows = await Promise.all(files.map(async (file) => [file, Bun.YAML.parse(await Bun.file(`${DIR}/${file}`).text()) as Workflow] as const));
  const found = problems(workflows);
  for (const problem of found) process.stderr.write(`check-action-pins: ${problem}\n`);
  if (found.length > 0) {
    process.stderr.write(`check-action-pins: ${found.length} action(s) not pinned at a full commit SHA\n`);
    return 1;
  }
  const count = workflows.flatMap(([file, workflow]) => usesOf(file, workflow)).length;
  process.stdout.write(`check-action-pins: the ${count} uses of ${files.join(', ')} are each pinned at a full commit SHA or local.\n`);
  return 0;
};

process.exit(await main());
