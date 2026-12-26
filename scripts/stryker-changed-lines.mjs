// The Stryker reporter of scripts/mutate-lines.ts. It is told of all faults before the first one is tried,
// and keeps only those that touch a changed line, in an order that treats each file the same. It writes
// down each result when it comes, because a run that is stopped at the time limit gives no report.
//
// Stryker's own line ranges (`--mutate a.ts:3-5`) are not used: they leave out a fault that starts on an
// old line and ends on a changed one, as in a condition over two lines, without a word.
//
// Plain JavaScript, because Stryker loads this file in Node.
import { appendFileSync, readFileSync, writeFileSync } from 'node:fs';
import { relative } from 'node:path';
import { cwd } from 'node:process';
import { PluginKind, declareFactoryPlugin } from '@stryker-mutator/api/plugin';

export const ASKED = 'reports/mutation/changed-lines.json';
export const FOUND = 'reports/mutation/changed-lines.jsonl';

/** @typedef {{ readonly path: string, readonly spans: ReadonlyArray<readonly [number, number]>, readonly gaps: ReadonlyArray<number> }} Changed */
/** @typedef {{ readonly files: ReadonlyArray<Changed>, readonly until: number }} Asked `until`: in milliseconds; a later result does not count */
/** @typedef {{ readonly start: { readonly line: number }, readonly end: { readonly line: number } }} Place its first line is 0 */
/** @typedef {{ readonly mutant: { readonly id: string, readonly fileName: string, readonly mutatorName: string, readonly replacement?: string, readonly location: Place } }} Plan */

/**
 * A fault touches a change when one of its lines is new, or when it starts before and ends after a place
 * where lines went out.
 * @param {Changed | undefined} changed
 * @param {Place} place
 * @returns {boolean}
 */
export const touches = (changed, place) => {
  const first = place.start.line + 1;
  const last = place.end.line + 1;
  return changed !== undefined && (changed.spans.some(([from, to]) => first <= to && from <= last) || changed.gaps.some((gap) => first <= gap && gap < last));
};

// Multiples of the golden section, each without its whole part, fall evenly between 0 and 1. In the order of
// these, the first faults of a file are spread over the whole file, for however many there is time.
const GOLDEN = 0.618_033_988_749_895;

/**
 * One fault of each file in turn, so that a run which ends too early has measured something of each file: the
 * small ones whole, and of the largest one what the others left it.
 * @template T
 * @param {ReadonlyArray<ReadonlyArray<T>>} files
 * @returns {ReadonlyArray<T>}
 */
export const inTurn = (files) =>
  files
    .flatMap((faults) =>
      faults
        .map((fault, at) => ({ fault, spread: (at * GOLDEN) % 1 }))
        .toSorted((a, b) => a.spread - b.spread)
        .map(({ fault }, turn) => ({ fault, turn }))
    )
    .toSorted((a, b) => a.turn - b.turn)
    .map(({ fault }) => fault);

/**
 * Stryker injects no argument into a factory that names no tokens, so a run reads and writes the two files above.
 * @param {string} [asked]
 * @param {string} [found]
 */
export const changedLinesReporter = (asked = ASKED, found = FOUND) => {
  /** @type {() => Asked} */
  const read = () => JSON.parse(readFileSync(asked, 'utf8'));
  return {
    /**
     * Stryker runs the plans of this very list, so what is taken out of it does not run.
     * @param {{ readonly mutantPlans: Plan[] }} event
     */
    onMutationTestingPlanReady: ({ mutantPlans }) => {
      const kept = read().files.map((changed) => mutantPlans.filter(({ mutant }) => relative(cwd(), mutant.fileName) === changed.path && touches(changed, mutant.location)));
      const plans = inTurn(kept);
      mutantPlans.splice(0, mutantPlans.length, ...plans);
      // GitHub ends an error at the end of its line, so a fault over more lines becomes one.
      const faults = plans.map(({ mutant }) => ({
        id: mutant.id,
        path: relative(cwd(), mutant.fileName),
        line: mutant.location.start.line + 1,
        what: `${mutant.mutatorName}: ${(mutant.replacement ?? '').replaceAll(/\s+/g, ' ').slice(0, 80)}`,
      }));
      writeFileSync(found, `${JSON.stringify({ at: Date.now(), faults })}\n`);
    },
    /** @param {{ readonly id: string, readonly status: string }} result */
    onMutantTested: ({ id, status }) => {
      const at = Date.now();
      if (at < read().until) appendFileSync(found, `${JSON.stringify({ at, id, status })}\n`);
    },
  };
};

export const strykerPlugins = [declareFactoryPlugin(PluginKind.Reporter, 'changed-lines', changedLinesReporter)];
