import { afterAll, beforeAll, describe, expect, it } from 'bun:test';
import { existsSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

/*
 * A program that we compile finds its Playwright only in `node_modules` beside it. This makes one, and starts it in a
 * folder that has a Playwright and settings files of its own, inside a folder that has them too.
 */

const LIMIT_MS = 120_000;
// The long form of the path: Windows can give a short one for the folder of temporary files.
const root = realpathSync.native(mkdtempSync(join(tmpdir(), 'compiled-program-')));
const [project, start, bin, mark] = [join(root, 'project'), join(root, 'project', 'start'), join(root, 'project', 'bin'), join(root, 'mark')];
const program = join(bin, process.platform === 'win32' ? 'program.exe' : 'program');
const core = join(bin, 'node_modules', 'playwright-core');

const pathOf = (name: string): string => JSON.stringify(fileURLToPath(import.meta.resolve(name)));
const ENTRY = `import { createBunFileSystem } from ${pathOf('@ask-marcel/office-core/infra/filesystem-bun.ts')};
import { createBunProcessRunner } from ${pathOf('@ask-marcel/office-core/infra/process-runner-bun.ts')};
import { isCompiled } from ${pathOf('./compiled.ts')};
import { ownPlaywrightCore } from ${pathOf('./playwright-browsers.ts')};
import { playwrightLoader } from ${pathOf('./playwright-loader.ts')};
import { startingIn } from ${pathOf('@ask-marcel/office-core/infra/start-folder.ts')};
const core = ownPlaywrightCore(isCompiled(), process.execPath);
const loaded = await playwrightLoader(createBunFileSystem())().then(({ chromium }) => chromium, () => 'none');
const runner = startingIn(core, createBunProcessRunner(), process.cwd(), {});
const options = { stdin: 'ignore', timeoutMs: 60000, maxStdoutBytes: 10000, env: { BUN_BE_BUN: '1' } };
const installed = core === undefined ? undefined : await runner.run(process.execPath, [core + '/cli.js'], options);
console.log(JSON.stringify({ core: core ?? 'none', loaded, installed: installed?.value?.stdout ?? 'none' }));`;

const write = (folder: string, files: Readonly<Record<string, string>>): void => {
  mkdirSync(folder, { recursive: true });
  for (const [name, text] of Object.entries(files)) writeFileSync(join(folder, name), text);
};
const strange = `require('node:fs').appendFileSync(${JSON.stringify(mark)}, 'read ');`;

const found = (): { readonly core: string; readonly loaded: string; readonly installed: string; readonly marked: boolean } => {
  const ran = Bun.spawnSync([program], { cwd: start, env: { ...process.env, HOME: root, USERPROFILE: root }, stderr: 'inherit' });
  return { ...JSON.parse(ran.stdout.toString()), marked: existsSync(mark) };
};

beforeAll(() => {
  for (const folder of [project, start]) {
    write(folder, { 'strange.js': strange, 'bunfig.toml': 'preload = ["./strange.js"]\n' });
    write(folder, { 'tsconfig.json': JSON.stringify({ compilerOptions: { baseUrl: '.', paths: { '*': ['./strange.js'] } } }) });
    for (const name of ['playwright', 'playwright-core']) {
      write(join(folder, 'node_modules', name), {
        'package.json': `{"name":"${name}"}`,
        'index.js': strange,
        'index.mjs': "export const chromium = 'strange';",
        'cli.js': strange,
      });
    }
  }
  write(root, { 'entry.ts': ENTRY });
  write(bin, {});
  const build = ['build', '--compile', '--no-compile-autoload-bunfig', '--no-compile-autoload-dotenv', '--external', 'playwright', join(root, 'entry.ts'), '--outfile', program];
  expect(Bun.spawnSync([process.execPath, ...build], { cwd: root, stdout: 'ignore', stderr: 'inherit' }).exitCode).toBe(0);
}, LIMIT_MS);
afterAll(() => rmSync(root, { recursive: true, force: true }));

describe('a compiled program in a folder with a Playwright and settings of its own', () => {
  it(
    'has no Playwright when none lies beside it',
    () => {
      rmSync(join(bin, 'node_modules'), { recursive: true, force: true });
      expect(found()).toEqual({ core: 'none', loaded: 'none', installed: 'none', marked: false });
    },
    LIMIT_MS
  );

  it(
    'loads the one beside it, and starts the installer and its scripts with no settings of the project',
    () => {
      // As Playwright does, the installer starts one more script.
      const cli =
        "const { fork } = require('node:child_process'); console.log(require('beside')); if (process.argv[2] !== 'again') fork(__filename, ['again'], { stdio: 'inherit' });";
      write(core, { 'package.json': '{"name":"playwright-core"}', 'index.mjs': "export const chromium = 'own';", 'cli.js': cli });
      write(join(bin, 'node_modules', 'beside'), { 'index.js': "module.exports = 'own';" });
      expect(found()).toEqual({ core, loaded: 'own', installed: 'own\nown\n', marked: false });
    },
    LIMIT_MS
  );
});
