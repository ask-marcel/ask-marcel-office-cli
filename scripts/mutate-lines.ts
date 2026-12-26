// The mutation check of .github/workflows/ci.yml: Stryker over the changed lines, for MUTATION_MINUTES
// (25) at most. It reads what `changed-lines.ts` prints on stdin.
//
//   bash scripts/mutate-changed.sh --lines | bun run scripts/mutate-lines.ts
//
// It is red when a file is under the break of stryker.conf.json with what was measured of it, and when
// Stryker failed, left out a file, measured nothing or stood still. The time limit alone is no failure: the faults that
// did not fit are named in the output, and on GitHub in the summary of the job.

import { spawn } from 'node:child_process';
import { appendFileSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import type { Changed } from './changed-lines.ts';
import { changedOf } from './changed-lines.ts';
import { ASKED, FOUND } from './stryker-changed-lines.mjs';

export type Fault = { readonly id: string; readonly path: string; readonly line: number; readonly what: string };

export type Run = {
  readonly files: ReadonlyArray<string>;
  // The faults of the changed lines, and the result of each that was tried in time. `undefined`: Stryker never came to them.
  readonly faults: ReadonlyArray<Fault> | undefined;
  readonly results: ReadonlyMap<string, string>;
  // How many files Stryker says it read.
  readonly taken: number | undefined;
  readonly exit: number;
  readonly outOfTime: boolean;
  // From the last result, or from the start of the faults when there is none, to the time limit.
  readonly silentMs: number;
  // Longer than this no Stryker that still works is silent.
  readonly longestMs: number;
};

export type Verdict = { readonly red: ReadonlyArray<string>; readonly lines: ReadonlyArray<string>; readonly notMeasured: ReadonlyArray<string> };

// Stryker's own scoring: a kill or a timeout is caught, a survivor or a fault that no test reached is
// missed, and one that never ran (a compile or runtime error, an ignored one) counts for nothing.
const CAUGHT: ReadonlySet<string> = new Set(['Killed', 'Timeout']);
const MISSED: ReadonlySet<string> = new Set(['Survived', 'NoCoverage']);

const placesOf = (faults: ReadonlyArray<Fault>): string => [...new Set(faults.map(({ line }) => line))].toSorted((a, b) => a - b).join(', ');

const minutesOf = (ms: number): string => (ms / 60_000).toFixed(1);

// With faults left: what is wrong besides the time.
const stoppedBy = (left: number, { outOfTime, silentMs, longestMs }: Run): string | undefined => {
  if (!outOfTime) return `Stryker ended by itself and left out ${left} fault(s)`;
  return silentMs > longestMs ? `Stryker stood still: no result in the last ${minutesOf(silentMs)} minutes, with ${left} fault(s) left` : undefined;
};

const brokenBy = (run: Run): string | undefined => {
  const { files, faults, results, taken, exit, outOfTime } = run;
  if (!outOfTime && exit !== 0) return `Stryker ended with exit ${exit}`;
  if (taken !== files.length) return `Stryker took ${taken ?? 'no'} file(s) of the ${files.length} it was given`;
  if (faults === undefined) return 'Stryker ended before it knew the faults of the changed lines';
  if (faults.length > 0 && results.size === 0) return 'Stryker measured nothing';
  const left = faults.filter(({ id }) => !results.has(id)).length;
  return left > 0 ? stoppedBy(left, run) : undefined;
};

export const verdictOf = (run: Run, threshold: number): Verdict => {
  const broken = brokenBy(run);
  if (broken !== undefined) return { red: [broken], lines: [], notMeasured: [] };
  const files = run.files.map((path) => {
    const faults = (run.faults ?? []).filter((fault) => fault.path === path);
    const having = (statuses: ReadonlySet<string>): ReadonlyArray<Fault> => faults.filter(({ id }) => statuses.has(run.results.get(id) ?? ''));
    const missed = having(MISSED);
    const caught = having(CAUGHT).length;
    const valid = caught + missed.length;
    const score = valid === 0 ? undefined : (caught / valid) * 100;
    return { path, faults, missed, caught, valid, score, left: faults.filter(({ id }) => !run.results.has(id)) };
  });
  const scored = (file: (typeof files)[number]): string => {
    if (file.faults.length === 0) return 'no fault to put in on the changed lines';
    return file.score === undefined ? 'no result that counts' : `${file.score.toFixed(2)}% (${file.caught} of ${file.valid} caught)`;
  };
  const missedIn = (file: (typeof files)[number]): string => file.missed.map(({ line, what }) => `line ${line} ${what}`).join('; ');
  return {
    red: files.filter(({ score }) => score !== undefined && score < threshold).map((file) => `${file.path} is under ${threshold}: ${scored(file)}, missed: ${missedIn(file)}`),
    lines: files.map((file) => `${file.path}  ${scored(file)}`),
    notMeasured: files.filter(({ left }) => left.length > 0).map(({ path, faults, left }) => `${path}: ${left.length} of ${faults.length} faults, on the lines ${placesOf(left)}`),
  };
};

// What the reporter wrote. A last line that was cut off by the end of Stryker is no result.
type Found = Pick<Run, 'faults' | 'results'> & { readonly startedAt: number | undefined; readonly lastAt: number | undefined };

export const foundIn = (text: string): Found => {
  const [first, ...rest] = text.split('\n').slice(0, -1);
  if (first === undefined) return { faults: undefined, results: new Map(), startedAt: undefined, lastAt: undefined };
  const { at, faults } = JSON.parse(first) as { readonly at: number; readonly faults: ReadonlyArray<Fault> };
  const results = rest.map((line) => JSON.parse(line) as { readonly at: number; readonly id: string; readonly status: string });
  return { faults, results: new Map(results.map(({ id, status }) => [id, status])), startedAt: at, lastAt: results.at(-1)?.at ?? at };
};

type Limits = { readonly timeoutMS?: number; readonly timeoutFactor?: number };

// Stryker ends each fault after timeoutFactor times its first run of the tests, plus timeoutMS. The time until it
// started with the faults holds that first run and more, and a minute goes on top for a slow machine.
export const silenceOf = ({ startedAt, lastAt }: Found, start: number, until: number, { timeoutMS = 5000, timeoutFactor = 1.5 }: Limits): Pick<Run, 'silentMs' | 'longestMs'> => ({
  silentMs: until - (lastAt ?? start),
  longestMs: timeoutFactor * ((startedAt ?? until) - start) + timeoutMS + 60_000,
});

const TAKEN = /Instrumented (\d+) source file\(s\)/;

// So long may Stryker take to end its tests and to take its sandbox away.
const GRACE_MS = 20_000;

type Ended = { readonly exit: number; readonly output: string; readonly stopped: boolean };

// Stryker starts tests that start programs of their own, so it gets a process group, and the stop is for the group.
const stryker = (until: number): Promise<Ended> =>
  new Promise((resolve) => {
    const child = spawn(process.execPath, ['x', 'stryker', 'run', join(import.meta.dir, 'stryker-changed-lines.conf.mjs')], {
      detached: true,
      stdio: ['ignore', 'pipe', 'inherit'],
    });
    const seen = { output: '', stopped: false };
    const end = (signal: NodeJS.Signals): void => {
      try {
        if (child.pid !== undefined) process.kill(-child.pid, signal);
      } catch {
        // the group is gone
      }
    };
    // A test that this stop ends would look like a caught fault. The reporter counts no result after
    // `until`, and the stop comes a second later.
    const stop = setTimeout(
      () => {
        seen.stopped = true;
        end('SIGTERM');
      },
      until - Date.now() + 1000
    );
    const kill = setTimeout(() => end('SIGKILL'), until - Date.now() + GRACE_MS);
    for (const signal of ['SIGINT', 'SIGTERM'] as const) process.once(signal, () => end('SIGKILL'));
    child.stdout.on('data', (data: Buffer) => {
      process.stdout.write(data);
      if (!TAKEN.test(seen.output)) seen.output += data.toString();
    });
    child.on('error', (error) => {
      console.error(error.message);
    });
    child.on('close', (code) => {
      clearTimeout(stop);
      clearTimeout(kill);
      end('SIGKILL');
      resolve({ exit: code ?? 1, ...seen });
    });
  });

const tell = ({ red, lines, notMeasured }: Verdict, minutes: number): void => {
  const github = process.env['GITHUB_ACTIONS'] === 'true';
  console.log(`mutate-lines: ${red.length === 0 ? 'green' : 'red'}`);
  for (const line of lines) console.log(`  ${line}`);
  for (const line of notMeasured) console.log(`${github ? '::warning title=not measured in time::' : '  not measured in time: '}${line}`);
  for (const line of red) console.log(`${github ? '::error title=mutation::' : '  red: '}${line}`);
  const summary = process.env['GITHUB_STEP_SUMMARY'];
  if (summary === undefined || summary === '') return;
  const list = (title: string, all: ReadonlyArray<string>): ReadonlyArray<string> => (all.length === 0 ? [] : ['', `**${title}**`, '', ...all.map((line) => `- ${line}`)]);
  const text = [
    '### Mutation of the changed lines',
    ...list('Red', red),
    ...list('Measured', lines),
    ...list(`Not measured in ${minutes} minutes, which is no failure`, notMeasured),
    '',
  ];
  appendFileSync(summary, text.join('\n'));
};

type Order = { readonly files: ReadonlyArray<Changed>; readonly minutes: number; readonly threshold: number; readonly limits: Limits };

// `undefined`: something in it cannot be read, and then nothing may pass for measured.
const orderOf = async (words: ReadonlyArray<string>): Promise<Order | undefined> => {
  const files = words.map((word) => changedOf(word)).filter((changed) => changed !== undefined);
  const minutes = Number(process.env['MUTATION_MINUTES'] ?? 25);
  const config = (await Bun.file('stryker.conf.json').json()) as Limits & { readonly thresholds?: { readonly break?: number | null } };
  const threshold = config.thresholds?.break ?? 0;
  return files.length === words.length && minutes > 0 && threshold > 0 ? { files, minutes, threshold, limits: config } : undefined;
};

const measured = async ({ files, minutes, limits }: Order): Promise<Run> => {
  const start = Date.now();
  const until = start + minutes * 60_000;
  mkdirSync(dirname(ASKED), { recursive: true });
  rmSync(FOUND, { force: true });
  writeFileSync(ASKED, JSON.stringify({ files, until }));
  const { exit, output, stopped } = await stryker(until);
  const file = Bun.file(FOUND);
  const found = foundIn((await file.exists()) ? await file.text() : '');
  const taken = TAKEN.exec(output)?.[1];
  return {
    files: files.map(({ path }) => path),
    faults: found.faults,
    results: found.results,
    taken: taken === undefined ? undefined : Number(taken),
    exit,
    outOfTime: stopped || Date.now() >= until,
    ...silenceOf(found, start, until, limits),
  };
};

const main = async (): Promise<number> => {
  const words = (await Bun.stdin.text()).split('\n').filter((line) => line !== '');
  if (words.length === 0) {
    console.log('mutate-lines: no changed line in the mutation scope');
    return 0;
  }
  const order = await orderOf(words);
  if (order === undefined) {
    console.error(`mutate-lines: cannot read the changed lines, MUTATION_MINUTES or the break of stryker.conf.json: ${words.join(' ')}`);
    return 1;
  }
  console.log(`mutate-lines: ${words.length} file(s), ${order.minutes} minutes at most`);
  for (const word of words) console.log(`  ${word}`);
  const run = await measured(order);
  const verdict = verdictOf(run, order.threshold);
  tell(verdict, order.minutes);
  if (verdict.notMeasured.length > 0) console.log(`mutate-lines: the last result came ${minutesOf(run.silentMs)} minutes before the end`);
  return verdict.red.length === 0 ? 0 : 1;
};

if (import.meta.main) process.exit(await main());
