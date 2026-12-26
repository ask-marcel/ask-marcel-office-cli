import { describe, expect, it } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { Place } from './stryker-changed-lines.mjs';
import { changedLinesReporter, inTurn, touches } from './stryker-changed-lines.mjs';

// Stryker counts lines from 0 when it tells of its faults, and a person from 1.
const on = (from: number, to: number): Place => ({ start: { line: from - 1 }, end: { line: to - 1 } });

describe('a fault that touches a change', () => {
  it('has a new line in it, wherever it starts and ends', () => {
    const changed = { path: 'a.ts', spans: [[5, 7]], gaps: [] } as const;

    expect([on(5, 5), on(7, 7), on(6, 6), on(1, 5), on(7, 9), on(1, 20)].every((place) => touches(changed, place))).toBe(true);
    expect([on(1, 4), on(4, 4), on(8, 8), on(8, 20)].some((place) => touches(changed, place))).toBe(false);
  });

  it('goes over a place where lines went out, and does not only stand next to it', () => {
    const changed = { path: 'a.ts', spans: [], gaps: [5] } as const;

    expect([on(5, 6), on(1, 20), on(1, 6), on(5, 9)].every((place) => touches(changed, place))).toBe(true);
    expect([on(5, 5), on(6, 6), on(1, 5), on(6, 9)].some((place) => touches(changed, place))).toBe(false);
  });

  it('is in a file that changed', () => {
    expect(touches(undefined, on(1, 100))).toBe(false);
  });
});

describe('the order of the faults', () => {
  const large = Array.from({ length: 1000 }, (_, at) => ({ file: 'large', at }));
  const small = Array.from({ length: 10 }, (_, at) => ({ file: 'small', at }));
  const middle = Array.from({ length: 50 }, (_, at) => ({ file: 'middle', at }));

  it('takes one of each file in turn, so whenever it ends the small files are done first and the largest has its share', () => {
    const order = inTurn([large, small, middle]);
    const among = (count: number, file: string): number => order.slice(0, count).filter((fault) => fault.file === file).length;

    expect(['large', 'small', 'middle'].map((file) => among(30, file))).toStrictEqual([10, 10, 10]);
    expect(['large', 'small', 'middle'].map((file) => among(110, file))).toStrictEqual([50, 10, 50]);
    expect(new Set(order).size).toBe(1060);
    expect(order).toHaveLength(1060);
  });

  it('spreads the first faults of a file over the whole file', () => {
    const first = inTurn([large]).slice(0, 100);
    const inEachTenth = Array.from({ length: 10 }, (_, tenth) => first.filter(({ at }) => Math.floor(at / 100) === tenth).length);

    expect(Math.min(...inEachTenth)).toBeGreaterThanOrEqual(8);
    expect(Math.max(...inEachTenth)).toBeLessThanOrEqual(12);
  });
});

describe('the results that count', () => {
  it('are those that came before the time was up: a test that the stop ends looks like a caught fault', () => {
    const dir = mkdtempSync(join(tmpdir(), 'changed-lines-'));
    try {
      const [asked, found] = [join(dir, 'asked.json'), join(dir, 'found.jsonl')];
      const reporter = changedLinesReporter(asked, found);
      const until = (at: number): void => writeFileSync(asked, JSON.stringify({ files: [], until: at }));

      until(Date.now() + 60_000);
      reporter.onMutationTestingPlanReady({ mutantPlans: [] });
      reporter.onMutantTested({ id: '1', status: 'Survived' });
      until(Date.now() - 1);
      reporter.onMutantTested({ id: '2', status: 'Killed' });

      expect(readFileSync(found, 'utf8')).toMatch(/^\{"at":\d{13},"faults":\[\]\}\n\{"at":\d{13},"id":"1","status":"Survived"\}\n$/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('name each fault by its line and its text, on one line, because GitHub ends an error at the end of its line', () => {
    const dir = mkdtempSync(join(tmpdir(), 'changed-lines-'));
    try {
      const [asked, found] = [join(dir, 'asked.json'), join(dir, 'found.jsonl')];
      writeFileSync(asked, JSON.stringify({ files: [{ path: 'src/a.ts', spans: [[3, 3]], gaps: [] }], until: 0 }));
      const mutant = { id: '1', fileName: join(process.cwd(), 'src/a.ts'), mutatorName: 'MethodExpression', replacement: 'all\n  .some(one)', location: on(2, 3) };
      changedLinesReporter(asked, found).onMutationTestingPlanReady({ mutantPlans: [{ mutant }] });

      expect(JSON.parse(readFileSync(found, 'utf8'))).toMatchObject({ faults: [{ id: '1', path: 'src/a.ts', line: 2, what: 'MethodExpression: all .some(one)' }] });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
