#!/usr/bin/env bun
/*
 * The daily run of the dependency audit and of the GitHub settings (CONTRIBUTING.md, CI).
 *
 * A new advisory in a dependency that nobody touched, or a setting changed by hand on GitHub, shows
 * up in no pull request. So .github/workflows/audit.yml runs each day (and by hand): one job audits
 * the locked dependency tree, and one job runs scripts/check-host.py as branches.yml runs it. The
 * workflow only reads. This check holds that shape: the schedule, the read-only permissions, both
 * jobs and their commands, and every action pinned at a full commit SHA.
 *
 *   --selftest  proves no schedule, a write permission, a missing audit, a missing settings check,
 *               a settings check with no token and an action at a tag are rejected, and a right
 *               workflow passes (rule 15.10).
 *
 * Exit codes: 0 audit.yml has that shape; 1 it does not.
 */

type Step = { readonly uses?: unknown; readonly run?: unknown; readonly env?: Readonly<Record<string, unknown>> };
type Job = { readonly permissions?: unknown; readonly steps?: ReadonlyArray<Step> };
type Workflow = { readonly on?: unknown; readonly permissions?: unknown; readonly jobs?: Readonly<Record<string, Job>> };

const FILE = '.github/workflows/audit.yml';
const ON = { schedule: [{ cron: '0 6 * * *' }], workflow_dispatch: null };
const READ_ONLY = { contents: 'read' };
const FULL_SHA = /^[\w.-]+\/[\w.-]+(\/[\w./-]+)?@[0-9a-f]{40}$/;
// The settings step as branches.yml runs it: the same script, the same token and ruleset.
const SETTINGS_ENV = { GH_TOKEN: '${{ github.token }}', RULESET: 'scripts/host-ruleset.json' };

const runs = (workflow: Workflow): ReadonlyArray<Step> => Object.values(workflow.jobs ?? {}).flatMap((job) => job.steps ?? []);
const hasRun = (workflow: Workflow, command: string): boolean => runs(workflow).some((step) => step.run === command);

const problems = (workflow: Workflow): ReadonlyArray<string> => {
  const settings = runs(workflow).find((step) => step.run === 'python3 scripts/check-host.py');
  return [
    ...(Bun.deepEquals(workflow.on, ON) ? [] : [`${FILE} does not run on the daily schedule 0 6 * * * and by hand, and on nothing else`]),
    ...(Bun.deepEquals(workflow.permissions, READ_ONLY) ? [] : [`${FILE} does not hold the permissions to contents: read`]),
    ...Object.entries(workflow.jobs ?? {})
      .filter(([, job]) => job.permissions !== undefined)
      .map(([id]) => `${FILE} job ${id} sets its own permissions; the workflow only reads`),
    ...['bun install --frozen-lockfile', 'bun audit --audit-level=high'].filter((command) => !hasRun(workflow, command)).map((command) => `${FILE} has no step that runs ${command}`),
    ...(settings === undefined ? [`${FILE} has no step that runs python3 scripts/check-host.py`] : []),
    ...(settings !== undefined && !Bun.deepEquals(settings.env, SETTINGS_ENV) ? [`${FILE}: the settings step does not have the token and ruleset of branches.yml`] : []),
    ...runs(workflow)
      .filter((step) => step.uses !== undefined && (typeof step.uses !== 'string' || !FULL_SHA.test(step.uses)))
      .map((step) => `${FILE}: uses ${String(step.uses)}, not owner/repo@<40 hex>`),
  ];
};

const selftest = (): number => {
  const checkout = { uses: `actions/checkout@${'1'.repeat(40)}` };
  const good: Workflow = {
    on: ON,
    permissions: READ_ONLY,
    jobs: {
      audit: { steps: [checkout, { uses: `oven-sh/setup-bun@${'2'.repeat(40)}` }, { run: 'bun install --frozen-lockfile' }, { run: 'bun audit --audit-level=high' }] },
      settings: { steps: [checkout, { run: 'python3 scripts/check-host.py', env: SETTINGS_ENV }] },
    },
  };
  const cases = [
    { name: 'a right workflow', found: problems(good).length, expected: 0 },
    { name: 'no schedule', found: problems({ ...good, on: { workflow_dispatch: null } }).length, expected: 1 },
    { name: 'a write permission', found: problems({ ...good, permissions: { contents: 'write' } }).length, expected: 1 },
    { name: 'a job with its own permissions', found: problems({ ...good, jobs: { ...good.jobs, settings: { ...good.jobs!['settings']!, permissions: { contents: 'write' } } } }).length, expected: 1 },
    { name: 'no audit', found: problems({ ...good, jobs: { settings: good.jobs!['settings']! } }).length, expected: 2 },
    { name: 'no settings check', found: problems({ ...good, jobs: { audit: good.jobs!['audit']! } }).length, expected: 1 },
    { name: 'a settings check with no token', found: problems({ ...good, jobs: { ...good.jobs, settings: { steps: [{ run: 'python3 scripts/check-host.py' }] } } }).length, expected: 1 },
    { name: 'an action at a tag', found: problems({ ...good, jobs: { ...good.jobs, settings: { steps: [{ uses: 'actions/checkout@v4' }, ...good.jobs!['settings']!.steps!.slice(1)] } } }).length, expected: 1 },
  ];
  const wrong = cases.filter((c) => c.found !== c.expected);
  for (const c of wrong) process.stderr.write(`check-audit-workflow: SELFTEST FAILED, ${c.name} gave ${c.found} problem(s), expected ${c.expected}\n`);
  if (wrong.length === 0)
    process.stdout.write(
      'check-audit-workflow: selftest passed (no schedule, a write permission, a job with its own permissions, no audit, no settings check, a settings check with no token and an action at a tag are rejected; a right workflow passes).\n'
    );
  return wrong.length === 0 ? 0 : 1;
};

const main = async (): Promise<number> => {
  if (process.argv.includes('--selftest')) return selftest();
  const file = Bun.file(FILE);
  const found = (await file.exists()) ? problems(Bun.YAML.parse(await file.text()) as Workflow) : [`${FILE} is missing`];
  for (const problem of found) process.stderr.write(`check-audit-workflow: ${problem}\n`);
  if (found.length > 0) return 1;
  process.stdout.write(`check-audit-workflow: ${FILE} audits the dependencies and checks the GitHub settings each day, read-only, with pinned actions.\n`);
  return 0;
};

process.exit(await main());
