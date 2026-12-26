// How Stryker runs for scripts/mutate-lines.ts: as stryker.conf.json of the folder it is started in says,
// but over the changed files, with the reporter that keeps only the faults of the changed lines. That
// script holds the break for each file, so here is none, and an exit code other than 0 is a crash.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { ASKED } from './stryker-changed-lines.mjs';

const shared = JSON.parse(readFileSync('stryker.conf.json', 'utf8'));
const { files } = JSON.parse(readFileSync(ASKED, 'utf8'));

export default {
  ...shared,
  mutate: files.map((/** @type {{ readonly path: string }} */ { path }) => path),
  plugins: ['@stryker-mutator/*', join(import.meta.dirname, 'stryker-changed-lines.mjs')],
  reporters: ['clear-text', 'progress', 'changed-lines'],
  thresholds: { ...shared.thresholds, break: null },
  incremental: false,
};
