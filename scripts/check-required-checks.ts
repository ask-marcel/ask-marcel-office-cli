#!/usr/bin/env bun
/*
 * The required checks of main are the checks ci.yml reports (CONTRIBUTING.md, Landing a branch).
 *
 * The ruleset of main (scripts/host-ruleset.json) requires each check by its name. GitHub names
 * the check of a job by the job's `name`, or by its id when it has none, and adds the values of
 * each matrix combination in brackets: `workspace (core, false)`, `mutation (0)`. A required check
 * that ci.yml does not report never passes, so every pull request waits for ever; a job that the
 * ruleset does not require can fail and the pull request still lands. A renamed job or a changed
 * matrix value does both. So the two sets of names must be equal, both ways, and each required
 * check must come from GitHub Actions (integration 15368), the app that reports them.
 *
 * A job whose name or matrix holds an expression, or whose matrix has an `exclude` or mixes
 * `include` with other keys, has names this check does not compute: it is a finding, never a pass.
 *
 *   --selftest  proves a required check that ci.yml does not report, a job that the ruleset does
 *               not require, a changed matrix value, another or no integration id, no
 *               required_status_checks rule and a matrix it cannot compute are rejected, and a
 *               right pair passes (rule 15.10).
 *
 * Exit codes: 0 the names are equal and each comes from GitHub Actions; 1 they are not.
 */

type Job = { readonly name?: string; readonly strategy?: { readonly matrix?: unknown } };
type Workflow = { readonly jobs?: Readonly<Record<string, Job>> };
type RequiredCheck = { readonly context?: string; readonly integration_id?: number };
type Rule = { readonly type?: string; readonly parameters?: { readonly required_status_checks?: ReadonlyArray<RequiredCheck> } };
type Ruleset = { readonly rules?: ReadonlyArray<Rule> };

const GITHUB_ACTIONS = 15368;

type Combination = ReadonlyArray<unknown>;

const product = (axes: ReadonlyArray<ReadonlyArray<unknown>>): ReadonlyArray<Combination> =>
  axes.reduce<ReadonlyArray<Combination>>((combos, axis) => combos.flatMap((combo) => axis.map((value) => [...combo, value])), [[]]);

// The values of each combination, in the order GitHub prints them, or undefined for a shape this check does not compute.
const combinations = (matrix: unknown): ReadonlyArray<Combination> | undefined => {
  if (matrix === undefined) return [[]];
  if (typeof matrix !== 'object' || matrix === null || Object.hasOwn(matrix, 'exclude')) return undefined;
  const { include, ...axes } = matrix as Readonly<Record<string, unknown>>;
  const lists = Object.values(axes);
  if (include === undefined && lists.every((list) => Array.isArray(list))) return product(lists as ReadonlyArray<ReadonlyArray<unknown>>);
  if (lists.length === 0 && Array.isArray(include)) return include.map((entry: unknown) => Object.values(entry as object));
  return undefined;
};

const scalar = (value: unknown): boolean => typeof value !== 'object' && !String(value).includes('${{');

// The names of the checks a job reports, or undefined when they hold an expression or an object.
const jobChecks = (id: string, job: Job): ReadonlyArray<string> | undefined => {
  const base = job.name ?? id;
  const combos = combinations(job.strategy?.matrix);
  if (combos === undefined || !scalar(base) || !combos.every((combo) => combo.every(scalar))) return undefined;
  return combos.map((combo) => (combo.length === 0 ? base : `${base} (${combo.map(String).join(', ')})`));
};

const requiredChecks = (ruleset: Ruleset): ReadonlyArray<RequiredCheck> =>
  (ruleset.rules ?? []).flatMap((rule) => (rule.type === 'required_status_checks' ? (rule.parameters?.required_status_checks ?? []) : []));

const problems = (workflow: Workflow, ruleset: Ruleset): ReadonlyArray<string> => {
  const jobs = Object.entries(workflow.jobs ?? {});
  const reported = jobs.flatMap(([id, job]) => jobChecks(id, job) ?? []);
  const required = requiredChecks(ruleset);
  const contexts = required.map((check) => check.context ?? '');
  return [
    ...jobs
      .filter(([id, job]) => jobChecks(id, job) === undefined)
      .map(([id]) => `cannot compute the check names of the ci.yml job ${id} (an expression, an object or an exclude)`),
    ...(required.length === 0 ? ['host-ruleset.json has no required_status_checks rule, or it names no check'] : []),
    ...contexts.filter((context) => !reported.includes(context)).map((context) => `the required check "${context}" is not a check ci.yml reports: every pull request waits for it`),
    ...reported
      .filter((name) => !contexts.includes(name))
      .map((name) => `ci.yml reports "${name}", which host-ruleset.json does not require: it can fail and the pull request still lands`),
    ...required
      .filter((check) => check.integration_id !== GITHUB_ACTIONS)
      .map((check) => `the required check "${check.context ?? ''}" names integration ${check.integration_id ?? '(none)'}, not GitHub Actions (${GITHUB_ACTIONS})`),
  ];
};

const selftest = (): number => {
  const workflow: Workflow = {
    jobs: {
      gates: {},
      build: { name: 'build on linux' },
      workspace: {
        strategy: {
          matrix: {
            include: [
              { folder: 'core', published: false },
              { folder: 'read', published: true },
            ],
          },
        },
      },
      mutation: { strategy: { matrix: { shard: [0, 1] } } },
    },
  };
  const names = ['gates', 'build on linux', 'workspace (core, false)', 'workspace (read, true)', 'mutation (0)', 'mutation (1)'];
  const ruleset = (checks: ReadonlyArray<RequiredCheck>): Ruleset => ({
    rules: [{ type: 'deletion' }, { type: 'required_status_checks', parameters: { required_status_checks: checks } }],
  });
  const required = (contexts: ReadonlyArray<string>): Ruleset => ruleset(contexts.map((context) => ({ context, integration_id: GITHUB_ACTIONS })));
  const withJob = (id: string, job: Job): Workflow => ({ jobs: { ...workflow.jobs, [id]: job } });
  const cases = [
    { name: 'a right pair', found: problems(workflow, required(names)).length, expected: 0 },
    { name: 'a required check that ci.yml does not report', found: problems(workflow, required([...names.slice(1), 'gate'])).length, expected: 2 },
    { name: 'a job that the ruleset does not require', found: problems(withJob('lint', {}), required(names)).length, expected: 1 },
    { name: 'a changed matrix value', found: problems(withJob('mutation', { strategy: { matrix: { shard: [0, 2] } } }), required(names)).length, expected: 2 },
    { name: 'another integration id', found: problems(workflow, ruleset(names.map((context) => ({ context, integration_id: 1 })))).length, expected: names.length },
    { name: 'no integration id', found: problems(workflow, ruleset(names.map((context) => ({ context })))).length, expected: names.length },
    { name: 'no required_status_checks rule', found: problems(workflow, { rules: [{ type: 'deletion' }] }).length, expected: names.length + 1 },
    {
      name: 'a matrix with an exclude',
      found: problems(withJob('mutation', { strategy: { matrix: { shard: [0, 1], exclude: [{ shard: 1 }] } } }), required(names)).length,
      expected: 3,
    },
    { name: 'a matrix from an expression', found: problems(withJob('mutation', { strategy: { matrix: '${{ fromJSON(inputs.shards) }}' } }), required(names)).length, expected: 3 },
    { name: 'a name from an expression', found: problems(withJob('gates', { name: '${{ github.job }}' }), required(names)).length, expected: 2 },
  ];
  const wrong = cases.filter((c) => c.found !== c.expected);
  for (const c of wrong) process.stderr.write(`check-required-checks: SELFTEST FAILED, ${c.name} gave ${c.found} problem(s), expected ${c.expected}\n`);
  if (wrong.length === 0)
    process.stdout.write(
      'check-required-checks: selftest passed (a required check that ci.yml does not report, a job that the ruleset does not require, a changed matrix value, another or no integration id, no required_status_checks rule, and a matrix or a name it cannot compute are rejected).\n'
    );
  return wrong.length === 0 ? 0 : 1;
};

const main = async (): Promise<number> => {
  if (process.argv.includes('--selftest')) return selftest();
  const workflow = Bun.YAML.parse(await Bun.file('.github/workflows/ci.yml').text()) as Workflow;
  const ruleset = (await Bun.file('scripts/host-ruleset.json').json()) as Ruleset;
  const found = problems(workflow, ruleset);
  for (const problem of found) process.stderr.write(`check-required-checks: ${problem}\n`);
  if (found.length > 0) return 1;
  process.stdout.write(
    `check-required-checks: host-ruleset.json requires exactly the ${requiredChecks(ruleset).length} checks that ci.yml reports, each from GitHub Actions (${GITHUB_ACTIONS}).\n`
  );
  return 0;
};

process.exit(await main());
