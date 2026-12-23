#!/usr/bin/env bun
/*
 * The weekly full mutation sweep (.github/workflows/mutation.yml) covers every
 * workspace folder, with all its shards. A folder or a shard that the matrix
 * forgets is a set of files that nobody sweeps, and the run is still green.
 * The check also holds that the sweep runs once a week and by hand, only
 * reads, and leaves machines for the checks of pull requests.
 *
 *   --selftest  proves a missing folder, a missing shard, a folder that is no
 *               workspace, a daily schedule, a write permission, too many
 *               machines, and no sweep step are rejected, and a right workflow
 *               passes (rule 15.10).
 *
 * Exit codes: 0 mutation.yml has that shape; 1 it does not.
 */

type Shard = { readonly folder?: string; readonly shard?: number; readonly count?: number };
type Step = { readonly run?: string; readonly env?: Readonly<Record<string, unknown>> };
type Job = {
  readonly permissions?: unknown;
  readonly strategy?: { readonly 'max-parallel'?: number; readonly matrix?: { readonly include?: ReadonlyArray<Shard> } };
  readonly steps?: ReadonlyArray<Step>;
};
type Workflow = {
  readonly on?: { readonly schedule?: ReadonlyArray<{ readonly cron?: string }>; readonly workflow_dispatch?: unknown };
  readonly permissions?: unknown;
  readonly jobs?: { readonly sweep?: Job };
};

const FILE = '.github/workflows/mutation.yml';
const WEEKLY = /^\d+ \d+ \* \* [0-6]$/;
const MAX_MACHINES = 8;
const SHARD_ENV = { SHARD_INDEX: '${{ matrix.shard }}', SHARD_COUNT: '${{ matrix.count }}' };

// The shards of a folder are 0 to count - 1, each one time, and all name the same count.
const isWhole = (shards: ReadonlyArray<Shard>): boolean => {
  const numbers = shards.map((one) => one.shard ?? -1).toSorted((a, b) => a - b);
  return numbers.every((number, at) => number === at) && shards.every((one) => one.count === shards.length);
};

const matrixProblems = (workspaces: ReadonlyArray<string>, shards: ReadonlyArray<Shard>): ReadonlyArray<string> => [
  ...workspaces.flatMap((folder) => {
    const own = shards.filter((one) => one.folder === folder);
    if (own.length === 0) return [`no shard sweeps the workspace folder ${folder}`];
    return isWhole(own) ? [] : [`the shards of ${folder} are not 0 to count - 1, each one time with the same count`];
  }),
  ...shards.filter((one) => !workspaces.includes(one.folder ?? '')).map((one) => `the matrix names ${one.folder ?? '(no folder)'}, which is not a workspace`),
];

const problems = (workspaces: ReadonlyArray<string>, workflow: Workflow): ReadonlyArray<string> => {
  const sweep = workflow.jobs?.sweep;
  const [timer, ...more] = workflow.on?.schedule ?? [];
  const step = sweep?.steps?.find((one) => one.run === 'bun run mutate:sweep');
  return [
    ...(WEEKLY.test(timer?.cron ?? '') && more.length === 0 ? [] : ['the sweep must have one schedule, once a week']),
    ...(workflow.on !== undefined && 'workflow_dispatch' in workflow.on ? [] : ['the sweep cannot be started by hand']),
    ...(Bun.deepEquals(workflow.permissions, { contents: 'read' }) && sweep?.permissions === undefined ? [] : ['the sweep must hold its permissions to contents: read']),
    ...((sweep?.strategy?.['max-parallel'] ?? Infinity) <= MAX_MACHINES ? [] : [`the sweep must take ${MAX_MACHINES} machines at a time or fewer`]),
    ...(Bun.deepEquals(step?.env, SHARD_ENV) ? [] : ['no step runs `bun run mutate:sweep` with the shard and the count of the matrix']),
    ...matrixProblems(workspaces, sweep?.strategy?.matrix?.include ?? []),
  ];
};

const selftest = (): number => {
  const workspaces = ['core', 'read'];
  const shards: ReadonlyArray<Shard> = [
    { folder: 'core', shard: 0, count: 1 },
    { folder: 'read', shard: 0, count: 2 },
    { folder: 'read', shard: 1, count: 2 },
  ];
  const sweep = (include: ReadonlyArray<Shard>, machines = 8, steps: ReadonlyArray<Step> = [{ run: 'bun run mutate:sweep', env: SHARD_ENV }]): Job => ({
    strategy: { 'max-parallel': machines, matrix: { include } },
    steps,
  });
  const good: Workflow = { on: { schedule: [{ cron: '23 19 * * 6' }], workflow_dispatch: null }, permissions: { contents: 'read' }, jobs: { sweep: sweep(shards) } };
  const withSweep = (job: Job): Workflow => ({ ...good, jobs: { sweep: job } });
  const cases: ReadonlyArray<readonly [string, Workflow, number]> = [
    ['a right workflow', good, 0],
    ['a missing folder', withSweep(sweep(shards.slice(1))), 1],
    ['a missing shard', withSweep(sweep(shards.slice(0, 2))), 1],
    ['a shard two times', withSweep(sweep([shards[0]!, shards[1]!, shards[1]!])), 1],
    ['a folder that is no workspace', withSweep(sweep([...shards, { folder: 'old', shard: 0, count: 1 }])), 1],
    ['a daily schedule', { ...good, on: { schedule: [{ cron: '23 19 * * *' }], workflow_dispatch: null } }, 1],
    ['no start by hand', { ...good, on: { schedule: [{ cron: '23 19 * * 6' }] } }, 1],
    ['a write permission', { ...good, permissions: { contents: 'write' } }, 1],
    ['a job with its own permissions', withSweep({ ...sweep(shards), permissions: { contents: 'write' } }), 1],
    ['too many machines', withSweep(sweep(shards, 20)), 1],
    ['no sweep step', withSweep(sweep(shards, 8, [])), 1],
    ['a step with no shard', withSweep(sweep(shards, 8, [{ run: 'bun run mutate:sweep' }])), 1],
  ];
  const wrong = cases.filter(([, workflow, expected]) => problems(workspaces, workflow).length !== expected);
  for (const [name, workflow, expected] of wrong)
    process.stderr.write(`check-mutation-workflow: SELFTEST FAILED, ${name} gave ${problems(workspaces, workflow).length} problem(s), expected ${expected}\n`);
  if (wrong.length === 0) process.stdout.write(`check-mutation-workflow: selftest passed (${cases.length - 1} wrong workflows are rejected; a right one passes).\n`);
  return wrong.length === 0 ? 0 : 1;
};

const main = async (): Promise<number> => {
  if (process.argv.includes('--selftest')) return selftest();
  const { workspaces } = (await Bun.file('package.json').json()) as { readonly workspaces: ReadonlyArray<string> };
  const file = Bun.file(FILE);
  const found = (await file.exists()) ? problems(workspaces, Bun.YAML.parse(await file.text()) as Workflow) : [`${FILE} is missing`];
  for (const problem of found) process.stderr.write(`check-mutation-workflow: ${problem}\n`);
  if (found.length > 0) return 1;
  process.stdout.write(`check-mutation-workflow: ${FILE} sweeps ${workspaces.join(', ')} once a week, all shards, read-only.\n`);
  return 0;
};

process.exit(await main());
