import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { SCRATCH_REPO_MS, inScratchRepo } from './scratch-repo.ts';

// The owner wants no very long test on GitHub (2026-12-26): each mutation step of ci.yml covers the
// changed lines and stops by itself after some 25 minutes.

type Step = { readonly name?: string; readonly run?: string; readonly env?: Readonly<Record<string, unknown>> };
type Workflow = { readonly jobs: Readonly<Record<string, { readonly 'timeout-minutes'?: number; readonly steps: ReadonlyArray<Step> }>> };

const { jobs } = Bun.YAML.parse(await Bun.file(join(import.meta.dir, '../.github/workflows/ci.yml')).text()) as Workflow;

const mutationOf = (job: string): Step => jobs[job]?.steps.find(({ name }) => name?.startsWith('mutation')) ?? {};

describe.each(['mutation', 'workspace'])('the mutation step of the job %s', (job) => {
  it('ends by itself well before the limit of its job, because a job that GitHub stops is red', () => {
    const minutes = Number(mutationOf(job).env?.['MUTATION_MINUTES']);
    const limit = Number(jobs[job]?.['timeout-minutes']);

    expect(minutes).toBeGreaterThan(0);
    expect(minutes).toBeLessThanOrEqual(25);
    expect(limit - minutes).toBeGreaterThanOrEqual(8);
    expect(limit).toBeLessThanOrEqual(45);
  });

  // Runs the step as GitHub does, in a folder of the workspace. A stand-in for mutate-changed.sh prints the base
  // that it was given, and one for bun prints its arguments and what it read.
  const step = (event: string, pushedFrom: (tip: string) => string, exits: { readonly list?: number; readonly check?: number } = {}): { readonly code: number; readonly out: string } => {
    const seen: Array<{ readonly code: number; readonly out: string }> = [];
    inScratchRepo((repo) => {
      repo.write('scripts/mutate-changed.sh', `echo "$* from \${BASE:-origin/main}"\nexit ${exits.list ?? 0}\n`);
      repo.write('bin/bun', `#!/usr/bin/env bash\necho "bun $*"\ncat\nexit ${exits.check ?? 0}\n`);
      repo.write('read/step.sh', String(mutationOf(job).run).replaceAll('${{ github.event_name }}', event));
      const tip = repo.commit('chore: start');
      const { code, out } = repo.run(['bash', '-c', 'chmod +x bin/bun && cd read && PATH="$PWD/../bin:$PATH" bash -e step.sh'], { PUSHED_FROM: pushedFrom(tip) });
      seen.push({ code, out: out.replaceAll(tip, 'TIP') });
    });
    return seen[0] ?? { code: -1, out: '' };
  };
  const told = (base: string): string => `bun run ../scripts/mutate-lines.ts\n--lines from ${base}\n`;

  it(
    'takes the lines since main on a pull request, and on a push those since the tip before it, or of the last commit when that tip is gone',
    () => {
      expect(step('pull_request', () => '')).toStrictEqual({ code: 0, out: told('origin/main') });
      expect(step('push', (tip) => tip)).toStrictEqual({ code: 0, out: told('TIP') });
      for (const gone of ['', '0'.repeat(40), 'a'.repeat(40)]) expect(step('push', () => gone)).toStrictEqual({ code: 0, out: told('HEAD~1') });
    },
    SCRATCH_REPO_MS
  );

  it(
    'is red when the lines cannot be listed, and when the check is red',
    () => {
      expect(step('pull_request', () => '', { list: 1 }).code).toBe(1);
      expect(step('pull_request', () => '', { check: 1 }).code).toBe(1);
    },
    SCRATCH_REPO_MS
  );
});
