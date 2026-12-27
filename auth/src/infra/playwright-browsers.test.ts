import { describe, expect, it } from 'bun:test';
import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { findPlaywrightCore, holdsBrowsers, loadWithBrowsers, otherVersions, ownBrowsersFolder, ownPlaywrightCore } from './playwright-browsers.ts';

const HOME = join('/home', 'robin');
const CORE = join('/app', 'node_modules', 'playwright-core');
const OWN = join(HOME, '.ask-marcel', 'browsers');

const REVISIONS = [
  { name: 'firefox', revision: '9' },
  { name: 'chromium', revision: '1217' },
  { name: 'chromium-headless-shell', revision: '1218', revisionOverrides: { 'mac12-arm64': '1100' } },
];

const diskWith = (...browsers: ReadonlyArray<string>): FileSystemFake => {
  const fs = createFileSystemFake();
  fs.seed(join(CORE, 'browsers.json'), JSON.stringify({ browsers: REVISIONS }));
  for (const browser of browsers) fs.seed(join(OWN, browser, 'INSTALLATION_COMPLETE'), '');
  return fs;
};

describe('the browsers that a folder holds', () => {
  it.each<readonly [string, ReadonlyArray<string>, boolean]>([
    ['both browsers of this version', ['chromium-1217', 'chromium_headless_shell-1218'], true],
    ['the revision that an old system has', ['chromium-1217', 'chromium_headless_shell-1100'], true],
    ['only the one with a window', ['chromium-1217'], false],
    ['only the one with no window', ['chromium_headless_shell-1218'], false],
    ['the browsers of another version', ['chromium-1300', 'chromium_headless_shell-1300'], false],
    ['nothing', [], false],
  ])('%s', async (_name, browsers, whole) => {
    expect(await holdsBrowsers(diskWith(...browsers), OWN, CORE)).toBe(whole);
  });

  it('counts for nothing when the versions of Playwright cannot be read, or name no Chromium', async () => {
    expect(await holdsBrowsers(createFileSystemFake(), OWN, CORE)).toBe(false);
    for (const list of ['{}', '{"browsers":[]}']) {
      const fs = createFileSystemFake();
      fs.seed(join(CORE, 'browsers.json'), list);
      expect(await holdsBrowsers(fs, OWN, CORE)).toBe(false);
    }
  });
});

describe('the browsers of other versions', () => {
  it('are none when the folder cannot be read', async () => {
    const fs = { ...diskWith(), list: async () => err({ type: 'io_failed' as const, message: 'no' }) };
    expect(await otherVersions(fs, OWN, CORE)).toEqual([]);
  });
});

describe('the folder that Playwright is loaded with', () => {
  const WHOLE = ['chromium-1217', 'chromium_headless_shell-1218'];
  const loadedWith = async (fs: FileSystemFake, env: Record<string, string | undefined>, playwrightCore: string | undefined = CORE): Promise<string | undefined> =>
    loadWithBrowsers({ fs, home: HOME, env, playwrightCore }, async () => env['PLAYWRIGHT_BROWSERS_PATH']);

  it('is our own when it holds the browsers, and the variable is gone after the load', async () => {
    const env: Record<string, string | undefined> = {};
    expect(await loadedWith(diskWith(...WHOLE), env)).toBe(OWN);
    expect(Object.keys(env)).toEqual([]);
  });

  it('is the shared one when ours does not hold the browsers of this version', async () => {
    expect(await loadedWith(diskWith('chromium-1217'), {})).toBeUndefined();
  });

  it('is the shared one when Playwright is not found', async () => {
    const fs = diskWith(...WHOLE);
    expect(await loadWithBrowsers({ fs, home: HOME, env: {}, playwrightCore: undefined }, async () => 'loaded')).toBe('loaded');
  });

  it('is the one of the user when the variable names it', async () => {
    const env = { PLAYWRIGHT_BROWSERS_PATH: '/data/browsers' };
    expect(await loadedWith(diskWith(...WHOLE), env)).toBe('/data/browsers');
    expect(env).toEqual({ PLAYWRIGHT_BROWSERS_PATH: '/data/browsers' });
  });

  it('is our own when the variable is empty, which Playwright reads as not set, and the variable is empty again after a load that fails', async () => {
    const env: Record<string, string | undefined> = { PLAYWRIGHT_BROWSERS_PATH: '' };
    const seen: Array<string | undefined> = [];
    const load = async (): Promise<never> => {
      seen.push(env['PLAYWRIGHT_BROWSERS_PATH']);
      throw new Error('cannot load');
    };
    await expect(loadWithBrowsers({ fs: diskWith(...WHOLE), home: HOME, env, playwrightCore: CORE }, load)).rejects.toThrow('cannot load');
    expect(seen).toEqual([OWN]);
    expect(env).toEqual({ PLAYWRIGHT_BROWSERS_PATH: '' });
  });

  it('is beside the token cache', () => {
    expect(ownBrowsersFolder(HOME)).toBe(OWN);
  });
});

describe('the folder of Playwright', () => {
  it('is found from the first place that has it, also when playwright-core lies inside playwright', () => {
    const root = realpathSync(mkdtempSync(join(tmpdir(), 'playwright-folder-')));
    try {
      const playwright = join(root, 'program', 'node_modules', 'playwright');
      const core = join(playwright, 'node_modules', 'playwright-core');
      mkdirSync(core, { recursive: true });
      for (const folder of [playwright, core]) writeFileSync(join(folder, 'package.json'), '{"name":"made-up","version":"1.0.0"}');
      expect(findPlaywrightCore([join(root, 'program', 'program.js')])).toBe(core);
      expect(findPlaywrightCore([join('/no', 'such', 'place.js'), join(root, 'program', 'program.js')])).toBe(core);
      expect(findPlaywrightCore([join('/no', 'such', 'place.js')])).toBeUndefined();
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });
});

describe('the Playwright of this program', () => {
  it('is, for a compiled program, only the one beside it, and never one in a folder above', () => {
    const root = realpathSync(mkdtempSync(join(tmpdir(), 'own-playwright-')));
    try {
      const program = join(root, 'bin', 'program');
      const place = (folder: string): string => join(folder, 'node_modules', 'playwright-core');
      const put = (folder: string): void => {
        mkdirSync(place(folder), { recursive: true });
        writeFileSync(join(place(folder), 'package.json'), '{}');
      };
      put(root);
      expect(ownPlaywrightCore(true, program)).toBeUndefined();
      put(join(root, 'bin'));
      expect(ownPlaywrightCore(true, program)).toBe(place(join(root, 'bin')));
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  it('is, for an installed one, that of its package', () => {
    expect(ownPlaywrightCore(false, '/no/such/program')).toBe(findPlaywrightCore([import.meta.url]) ?? 'none');
  });
});
