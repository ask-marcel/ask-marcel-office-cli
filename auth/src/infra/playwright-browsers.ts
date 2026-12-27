/*
 * Where Playwright finds its own Chromium, the browser for a computer with no
 * Edge and no Chrome.
 *
 * Every program on the computer shares the default folder of Playwright, and each
 * install there deletes the browsers that no living package names. A package that
 * was moved or replaced counts as not living, so the next install of another
 * project can delete our browser (reproduced with Playwright 1.59.1). So
 * `install-browser` uses a folder of our own, beside the token cache.
 *
 * The order: the folder that the user names in PLAYWRIGHT_BROWSERS_PATH, then our
 * own when it holds the browsers of this version, then the shared one.
 */
import { existsSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import type { FileSystem, FolderListing } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';

/** The variable of Playwright. It is read one time, when Playwright is loaded. */
export const BROWSERS_VARIABLE = 'PLAYWRIGHT_BROWSERS_PATH';

export const ownBrowsersFolder = (home: string): string => join(home, '.ask-marcel', 'browsers');

// A sign-in needs a window, and a renewal of a Teams token none: that is another browser.
const NEEDED: ReadonlyArray<string> = ['chromium', 'chromium-headless-shell'];
// Playwright writes it in the folder of a browser when the download is whole.
const WHOLE = 'INSTALLATION_COMPLETE';

// Each installed browser has a folder with its name and its revision.
const BROWSER_FOLDER = /^(?:chromium|chromium_headless_shell|ffmpeg)-\d+$/;

type Descriptor = { readonly name?: string; readonly revision?: string; readonly revisionOverrides?: Readonly<Record<string, string>> };

/** The folder of playwright-core, from the first place that finds it. */
export const findPlaywrightCore = (places: ReadonlyArray<string>): string | undefined => {
  for (const place of places) {
    try {
      const playwright = createRequire(place).resolve('playwright/package.json');
      return dirname(createRequire(playwright).resolve('playwright-core/package.json'));
    } catch {
      // Not from here: the next place is asked.
    }
  }
  return undefined;
};

/**
 * The Playwright of this program, and never one of the folder where it starts. A
 * program that we compiled holds none: there it lies in `node_modules` beside the
 * program, and only that folder counts, with no search in the folders above.
 */
export const ownPlaywrightCore = (compiled: boolean, execPath: string): string | undefined => {
  if (!compiled) return findPlaywrightCore([import.meta.url]);
  const core = join(dirname(execPath), 'node_modules', 'playwright-core');
  return existsSync(join(core, 'package.json')) ? core : undefined;
};

const readDescriptors = async (fs: FileSystem, playwrightCore: string): Promise<ReadonlyArray<Descriptor>> => {
  const listed = await fs.readJson<{ readonly browsers?: ReadonlyArray<Descriptor> }>(join(playwrightCore, 'browsers.json'));
  return listed.ok ? (listed.value.browsers ?? []) : [];
};

// An old system can have a revision of its own.
const foldersOf = ({ name = '', revision, revisionOverrides }: Descriptor): ReadonlyArray<string> =>
  [revision, ...Object.values(revisionOverrides ?? {})].map((one) => `${name.replaceAll('-', '_')}-${one}`);

/** The browsers in `folder` that this Playwright version never starts. Another of our programs can still use them. */
export const otherVersions = async (fs: FileSystem & FolderListing, folder: string, playwrightCore: string): Promise<ReadonlyArray<string>> => {
  const known = new Set((await readDescriptors(fs, playwrightCore)).flatMap(foldersOf));
  const listed = await fs.list(folder);
  return listed.ok ? listed.value.filter((name) => BROWSER_FOLDER.test(name) && !known.has(name)).toSorted((one, other) => one.localeCompare(other)) : [];
};

/** Whether `folder` holds, whole, each browser that this Playwright version starts. */
export const holdsBrowsers = async (fs: FileSystem, folder: string, playwrightCore: string): Promise<boolean> => {
  const descriptors = await readDescriptors(fs, playwrightCore);
  for (const name of NEEDED) {
    const folders = descriptors.filter((one) => one.name === name).flatMap(foldersOf);
    const whole = await Promise.all(folders.map((browser) => fs.readBytes(join(folder, browser, WHOLE))));
    if (!whole.some((marker) => marker.ok)) return false;
  }
  return true;
};

export type BrowsersDeps = {
  readonly fs: FileSystem;
  readonly home: string;
  readonly env: Record<string, string | undefined>;
  readonly playwrightCore: string | undefined;
};

/** Loads Playwright so that it looks in our own folder, when that is the one to use. */
export const loadWithBrowsers = async <T>({ fs, home, env, playwrightCore }: BrowsersDeps, load: () => Promise<T>): Promise<T> => {
  const before = env[BROWSERS_VARIABLE];
  const own = ownBrowsersFolder(home);
  if (before || playwrightCore === undefined || !(await holdsBrowsers(fs, own, playwrightCore))) return load();
  env[BROWSERS_VARIABLE] = own;
  try {
    return await load();
  } finally {
    // Not for the programs that this one starts, nor for one that uses it as a library.
    if (before === undefined) delete env[BROWSERS_VARIABLE];
    else env[BROWSERS_VARIABLE] = before;
  }
};
