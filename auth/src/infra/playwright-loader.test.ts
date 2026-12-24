import { afterAll, describe, expect, it } from 'bun:test';
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { findPlaywrightCore } from './playwright-browsers.ts';

/*
 * Playwright reads its variable one time, when it is loaded. So this runs the real
 * loader in a second program with an empty home, and asks the real Playwright where
 * its Chromium is. Nothing is started and nothing is downloaded.
 */

const root = realpathSync(mkdtempSync(join(tmpdir(), 'playwright-loader-')));
afterAll(() => rmSync(root, { recursive: true, force: true }));

// By name, since the copy of this folder that the mutation run tests has no core beside it.
const pathOf = (name: string): string => JSON.stringify(fileURLToPath(import.meta.resolve(name)));
const PROGRAM = `const { playwrightLoader } = await import(${pathOf('./playwright-loader.ts')});
const { createBunFileSystem } = await import(${pathOf('@ask-marcel/office-core/infra/filesystem-bun.ts')});
const { chromium } = await playwrightLoader(createBunFileSystem())();
process.stdout.write(JSON.stringify({ path: chromium.executablePath(), left: process.env['PLAYWRIGHT_BROWSERS_PATH'] || 'not set' }));`;

const core = findPlaywrightCore([import.meta.url]) ?? '';
const { browsers } = JSON.parse(readFileSync(join(core, 'browsers.json'), 'utf8')) as { browsers: ReadonlyArray<{ name: string; revision: string }> };

const askPlaywright = async (home: string, variable?: string): Promise<{ readonly path: string; readonly left: string }> => {
  // An empty variable counts as not set, for Playwright and for the loader.
  const env = { ...process.env, HOME: home, USERPROFILE: home, PLAYWRIGHT_BROWSERS_PATH: variable ?? '' };
  const child = Bun.spawn([process.execPath, '-e', PROGRAM], { env, stdout: 'pipe', stderr: 'inherit' });
  return JSON.parse(await new Response(child.stdout).text()) as { path: string; left: string };
};

const homeWithBrowsers = (name: string): { readonly home: string; readonly own: string } => {
  const home = join(root, name);
  const own = join(home, '.ask-marcel', 'browsers');
  for (const browser of browsers.filter((one) => ['chromium', 'chromium-headless-shell'].includes(one.name))) {
    const folder = join(own, `${browser.name.replaceAll('-', '_')}-${browser.revision}`);
    mkdirSync(folder, { recursive: true });
    writeFileSync(join(folder, 'INSTALLATION_COMPLETE'), '');
  }
  return { home, own };
};

describe('the real Playwright, as the sign-in loads it', () => {
  it('looks in our own folder when the browsers are there, and leaves no variable behind', async () => {
    const { home, own } = homeWithBrowsers('own');
    const asked = await askPlaywright(home);
    expect(asked.path.startsWith(join(own, 'chromium-'))).toBe(true);
    expect(asked.left).toBe('not set');
  }, 30_000);

  it('looks in its shared folder when our own has no browser', async () => {
    const home = join(root, 'shared');
    mkdirSync(home);
    const { path } = await askPlaywright(home);
    expect(path).toContain('ms-playwright');
    expect(path).not.toContain('.ask-marcel');
  }, 30_000);

  it('looks in the folder that the user names, also when our own has the browsers', async () => {
    const { home } = homeWithBrowsers('named');
    const named = join(root, 'named-by-the-user');
    expect((await askPlaywright(home, named)).path.startsWith(join(named, 'chromium-'))).toBe(true);
  }, 30_000);
});
