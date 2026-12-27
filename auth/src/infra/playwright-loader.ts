/*
 * Real Playwright loader — production wiring only.
 *
 * This file is the dynamic-import boundary between the rest of the codebase
 * and the `playwright` runtime dependency. It exists so that `browser-auth.ts`
 * itself stays 100% unit-testable: tests pass a fake loader to
 * `createPlaywrightApi`, while production passes `playwrightLoader`.
 *
 * It holds the wiring alone, by design: which folder of browsers Playwright uses
 * is decided in `playwright-browsers.ts`. `scripts/check-coverage.ts` SKIPS this
 * file for that reason — see the `production-wiring` skip rule there.
 * `playwright-loader.test.ts` runs it in a second program.
 */

import { homedir } from 'node:os';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import type { FileSystem } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { PlaywrightLoader } from './browser-auth.ts';
import { isCompiled } from './compiled.ts';
import { loadWithBrowsers, ownPlaywrightCore } from './playwright-browsers.ts';

export const playwrightLoader = (fs: FileSystem): PlaywrightLoader => {
  const compiled = isCompiled();
  // A compiled program names the file: by its name alone, Playwright would be looked for in the folder where the program starts.
  const beside = pathToFileURL(join(dirname(process.execPath), 'node_modules', 'playwright-core', 'index.mjs')).href;
  const load: PlaywrightLoader = async () => (compiled ? import(beside) : import('playwright'));
  return async () => loadWithBrowsers({ fs, home: homedir(), env: process.env, playwrightCore: ownPlaywrightCore(compiled, process.execPath) }, load);
};
