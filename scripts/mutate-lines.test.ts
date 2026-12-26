import { describe, expect, it } from 'bun:test';
import { existsSync, readFileSync, symlinkSync } from 'node:fs';
import { join } from 'node:path';
import type { Fault, Run } from './mutate-lines.ts';
import { foundIn, silenceOf, verdictOf } from './mutate-lines.ts';
import type { Ran } from './scratch-repo.ts';
import { SCRATCH_REPO_MS, inScratchRepo } from './scratch-repo.ts';

const faultsOf = (path: string, count: number): ReadonlyArray<Fault> =>
  Array.from({ length: count }, (_, at) => ({ id: `${path}${at}`, path, line: at + 1, what: 'BooleanLiteral: false' }));

// The first `caught` faults of a.ts were caught, the next `missed` were not, and the rest was not tried.
const runOf = (all: number, caught: number, missed: number, more: Partial<Run> = {}): Run => {
  const faults = faultsOf('a.ts', all);
  const results = faults.slice(0, caught + missed).map(({ id }, at) => [id, at < caught ? 'Killed' : 'Survived'] as const);
  return { files: ['a.ts'], faults, results: new Map(results), taken: 1, exit: 0, outOfTime: false, silentMs: 0, longestMs: 60_000, ...more };
};

describe('the verdict on the changed lines', () => {
  it('is green at the break and red under it, and then says which faults were missed', () => {
    expect(verdictOf(runOf(10, 9, 1), 90)).toStrictEqual({ red: [], lines: ['a.ts  90.00% (9 of 10 caught)'], notMeasured: [] });
    expect(verdictOf(runOf(9, 8, 1), 90).red).toStrictEqual(['a.ts is under 90: 88.89% (8 of 9 caught), missed: line 9 BooleanLiteral: false']);
  });

  it('holds each file to the break by itself, whatever the others have', () => {
    const faults = [...faultsOf('a.ts', 98), ...faultsOf('b.ts', 2)];
    const results = new Map(faults.map(({ id, path }) => [id, path === 'a.ts' ? 'Timeout' : 'NoCoverage']));

    expect(verdictOf(runOf(0, 0, 0, { files: ['a.ts', 'b.ts'], faults, results, taken: 2 }), 90).red).toHaveLength(1);
  });

  it('names what did not fit in the time and stays green, and is red when what was measured is under the break', () => {
    expect(verdictOf(runOf(12, 10, 0, { exit: 143, outOfTime: true }), 90)).toStrictEqual({
      red: [],
      lines: ['a.ts  100.00% (10 of 10 caught)'],
      notMeasured: ['a.ts: 2 of 12 faults, on the lines 11, 12'],
    });
    const under = verdictOf(runOf(12, 5, 5, { exit: 143, outOfTime: true }), 90);
    expect([under.red.length, under.notMeasured.length]).toStrictEqual([1, 1]);
  });

  it('is red when Stryker failed, left out a file or a fault, never knew the faults, or measured nothing, out of time or not', () => {
    const red = (run: Run): string => verdictOf(run, 90).red.join();

    expect(red(runOf(10, 10, 0, { exit: 1 }))).toBe('Stryker ended with exit 1');
    expect(red(runOf(10, 10, 0, { taken: 0 }))).toBe('Stryker took 0 file(s) of the 1 it was given');
    expect(red(runOf(10, 10, 0, { taken: undefined }))).toBe('Stryker took no file(s) of the 1 it was given');
    expect(red(runOf(10, 9, 0))).toBe('Stryker ended by itself and left out 1 fault(s)');
    expect(red(runOf(0, 0, 0, { faults: undefined, outOfTime: true }))).toBe('Stryker ended before it knew the faults of the changed lines');
    expect(red(runOf(10, 0, 0, { outOfTime: true }))).toBe('Stryker measured nothing');
  });

  it('is green for a file whose changed lines have no fault to put in, and for one with no result that counts', () => {
    const compileError = runOf(1, 1, 0, { results: new Map([['a.ts0', 'CompileError']]) });

    expect(verdictOf(runOf(0, 0, 0), 90)).toStrictEqual({ red: [], lines: ['a.ts  no fault to put in on the changed lines'], notMeasured: [] });
    expect(verdictOf(compileError, 90)).toStrictEqual({ red: [], lines: ['a.ts  no result that counts'], notMeasured: [] });
  });

  it('is red when Stryker stood still at the end, longer than one fault can take, and green when the last result came short before it', () => {
    const outOfTime = { exit: 143, outOfTime: true, longestMs: 240_000 };

    expect(verdictOf(runOf(12, 10, 0, { ...outOfTime, silentMs: 240_000 }), 90).red).toStrictEqual([]);
    expect(verdictOf(runOf(12, 10, 0, { ...outOfTime, silentMs: 240_001 }), 90).red).toStrictEqual([
      'Stryker stood still: no result in the last 4.0 minutes, with 2 fault(s) left',
    ]);
    // All faults were tried, and only the end of Stryker took long.
    expect(verdictOf(runOf(12, 12, 0, { ...outOfTime, silentMs: 900_000 }), 90).red).toStrictEqual([]);
  });

  it('counts the silence from the last result, and allows the time that Stryker gives a fault, by its first run of the tests, and a minute more', () => {
    const found = { faults: [], results: new Map(), startedAt: 101_000, lastAt: 500_000 };

    expect(silenceOf(found, 1000, 900_000, { timeoutMS: 30_000, timeoutFactor: 2 })).toStrictEqual({ silentMs: 400_000, longestMs: 290_000 });
    expect(silenceOf(found, 1000, 900_000, {})).toStrictEqual({ silentMs: 400_000, longestMs: 215_000 });
  });

  it('reads no result from a line that the end of Stryker cut off', () => {
    const nothing = { faults: undefined, results: new Map(), startedAt: undefined, lastAt: undefined };

    expect(foundIn('{"at":5,"faults":[]}\n{"at":7,"id":"1","status":"Killed"}\n{"at":9,"id":"2","sta')).toStrictEqual({
      faults: [],
      results: new Map([['1', 'Killed']]),
      startedAt: 5,
      lastAt: 7,
    });
    expect(foundIn('{"at":5,"faults":[]}\n')).toStrictEqual({ faults: [], results: new Map(), startedAt: 5, lastAt: 5 });
    expect(foundIn('{"at":5,"faults":[{"id":"1"')).toStrictEqual(nothing);
    expect(foundIn('')).toStrictEqual(nothing);
  });
});

// The real Stryker, over a small project whose test command is a line of bash.
const SOURCES = {
  'src/domain/both.ts': 'export const both = (a: boolean, b: boolean): boolean =>\n  a &&\n  b;\nexport const old = (n: number): number => n + 1;\n',
  'src/domain/plus.ts': 'export const plus = (n: number): number => n + 2;\n',
  'src/domain/shape.ts': 'export type Shape = { readonly n: number };\n',
};

type Measured = Ran & { readonly summary: string; readonly sandboxLeft: boolean };

const measure = (words: ReadonlyArray<string>, command: string, env: Readonly<Record<string, string>> = {}): Measured => {
  const seen: Measured[] = [];
  inScratchRepo((repo) => {
    for (const [path, content] of Object.entries(SOURCES)) repo.write(path, content);
    const conf = {
      packageManager: 'npm',
      testRunner: 'command',
      commandRunner: { command },
      thresholds: { high: 95, low: 90, break: 90 },
      concurrency: 2,
      tempDirName: '.stryker-tmp',
    };
    repo.write('stryker.conf.json', JSON.stringify(conf));
    repo.write('words', `${words.join('\n')}\n`);
    symlinkSync(join(import.meta.dir, '..', 'node_modules'), join(repo.dir, 'node_modules'));
    const summary = join(repo.dir, 'summary.md');
    const ran = repo.run(['bash', '-c', `bun run "${join(import.meta.dir, 'mutate-lines.ts')}" < words`], { GITHUB_STEP_SUMMARY: summary, GITHUB_ACTIONS: '', ...env });
    seen.push({ ...ran, summary: existsSync(summary) ? readFileSync(summary, 'utf8') : '', sandboxLeft: existsSync(join(repo.dir, '.stryker-tmp')) });
  });
  return seen[0] ?? { code: -1, out: '', err: '', summary: '', sandboxLeft: false };
};

const CATCHES_ALL = 'test -z "$__STRYKER_ACTIVE_MUTANT__"';

describe('running Stryker over the changed lines', () => {
  it(
    'puts in the faults that touch a changed line, also one that starts on an old line, and no other',
    () => {
      const ran = measure(['src/domain/both.ts:3-3', 'src/domain/shape.ts:1-1'], CATCHES_ALL);

      expect(ran).toMatchObject({ code: 0, sandboxLeft: false });
      // the whole function, and the three faults of the condition over the lines 2 and 3; not the two of line 4
      expect(ran.summary).toContain('- src/domain/both.ts  100.00% (4 of 4 caught)\n');
      expect(ran.summary).toContain('- src/domain/shape.ts  no fault to put in on the changed lines\n');
      expect(ran.summary).not.toContain('Not measured');
    },
    SCRATCH_REPO_MS
  );

  it(
    'is red when the tests miss a fault of a changed line, and when Stryker itself fails',
    () => {
      const missed = measure(['src/domain/plus.ts:1-1'], 'true');
      const onGitHub = measure(['src/domain/both.ts:3-3'], 'true', { GITHUB_ACTIONS: 'true' });
      const failed = measure(['src/domain/plus.ts:1-1'], 'false');
      const gone = measure(['src/domain/plus.ts:1-1', 'src/domain/gone.ts:1-1'], CATCHES_ALL);

      expect(missed.code).toBe(1);
      expect(missed.summary).toContain('- src/domain/plus.ts is under 90: 0.00% (0 of 2 caught), missed: line 1 ');
      expect(onGitHub.out).toMatch(/^::error title=mutation::src\/domain\/both\.ts is under 90: .*missed: .*line 2 LogicalOperator: a \|\| b(;|$)/m);
      expect(failed.code).toBe(1);
      expect(failed.summary).toContain('- Stryker ended with exit 1\n');
      expect(gone.code).toBe(1);
      expect(gone.summary).toContain('- Stryker took 1 file(s) of the 2 it was given\n');
    },
    SCRATCH_REPO_MS
  );

  it(
    'stops at the time limit, leaves no test running, and names what it did not come to',
    () => {
      // The third fault and all after it wait for a minute, longer than the limit of 15 seconds. The part of a second
      // tells this run from another one of the same test on this computer.
      const wait = `sleep 61.${process.pid}`;
      const command = `test -z "$__STRYKER_ACTIVE_MUTANT__" || { [ "$(ls | grep -c tried-)" -lt 2 ] || exec ${wait}; touch "tried-$__STRYKER_ACTIVE_MUTANT__"; exit 1; }`;
      const ran = measure(['src/domain/both.ts:1-4', 'src/domain/plus.ts:1-1'], command, { MUTATION_MINUTES: '0.25' });

      expect(ran.code).toBe(0);
      expect(ran.summary).toMatch(/Not measured in 0\.25 minutes, which is no failure\*\*\n\n- src\/domain\/both\.ts: \d of 6 faults, on the lines /);
      expect(ran.out).toMatch(/the last result came 0\.\d minutes before the end/);
      expect(Bun.spawnSync(['pgrep', '-f', wait]).stdout.toString()).toBe('');
    },
    SCRATCH_REPO_MS
  );

  it(
    'has nothing to do without a changed line, and does not start on words or a limit that it cannot read',
    () => {
      expect(measure([], 'true')).toMatchObject({ code: 0, summary: '' });
      expect(measure(['src/domain/plus.ts'], 'true')).toMatchObject({ code: 1, summary: '' });
      expect(measure(['src/domain/plus.ts:1-1'], CATCHES_ALL, { MUTATION_MINUTES: 'long' })).toMatchObject({ code: 1, summary: '' });
    },
    SCRATCH_REPO_MS
  );
});
