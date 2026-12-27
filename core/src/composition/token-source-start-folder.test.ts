import { afterAll, describe, expect, it } from 'bun:test';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

/*
 * A token helper that Bun runs, asked by a program that Node, or a compiled one, would be: the program starts in a folder
 * with settings files of Bun, and the helper lies in a project with a tsconfig.json.
 */

const root = realpathSync.native(mkdtempSync(join(tmpdir(), 'token-source-folder-')));
afterAll(() => rmSync(root, { recursive: true, force: true }));
const [user, project, mark] = [join(root, 'user'), join(root, 'project'), join(root, 'mark')];
const dist = join(project, 'auth', 'dist');

const pathOf = (name: string): string => JSON.stringify(fileURLToPath(new URL(name, import.meta.url)));
// The settings files come only after the start of the program, so that its own Bun does not read them.
const PROGRAM = `const { writeFileSync } = await import('node:fs');
const { createEnvThenHelperTokenSource } = await import(${pathOf('./token-source.ts')});
const { createBunFileSystem } = await import(${pathOf('../infra/filesystem-bun.ts')});
const { createBunProcessRunner } = await import(${pathOf('../infra/process-runner-bun.ts')});
writeFileSync('bunfig.toml', 'preload = ["./strange.js"]');
writeFileSync('.env', 'START_FOLDER_TEST=read');
const source = createEnvThenHelperTokenSource({ env: process.env, home: ${JSON.stringify(root)}, fs: createBunFileSystem(), runner: createBunProcessRunner(), interactive: false });
console.log(JSON.stringify(await source.graphToken('basic')));`;

describe('the token helper of a sign-in with Bun', () => {
  it('reads no settings file in the folder of the user, nor of the project around it', () => {
    for (const folder of [user, dist, join(root, '.ask-marcel'), join(project, 'auth', 'node_modules', 'beside')]) mkdirSync(folder, { recursive: true });
    const strange = `require('node:fs').writeFileSync(${JSON.stringify(mark)}, 'read');`;
    for (const folder of [user, project]) writeFileSync(join(folder, 'strange.js'), strange);
    writeFileSync(join(project, 'tsconfig.json'), '{"compilerOptions":{"baseUrl":".","paths":{"*":["./strange.js"]}}}');
    writeFileSync(join(project, 'auth', 'package.json'), '{"name":"auth"}');
    writeFileSync(join(project, 'auth', 'node_modules', 'beside', 'index.js'), "module.exports = 'own';");
    const entry = join(dist, 'token.js');
    const seen = join(root, 'seen');
    writeFileSync(
      entry,
      `require('node:fs').writeFileSync(${JSON.stringify(seen)}, [require('beside'), process.env['START_FOLDER_TEST'] ?? 'nothing', process.env['INIT_CWD']].join(' '));`
    );
    writeFileSync(join(root, '.ask-marcel', 'token-helper.json'), JSON.stringify({ execPath: process.execPath, entry, version: '1.0.0' }));
    const env = Object.fromEntries(Object.entries(process.env).filter(([name]) => !name.startsWith('ASKMARCEL_') && name !== 'INIT_CWD'));
    const ran = Bun.spawnSync([process.execPath, '-e', PROGRAM], { cwd: user, env, stderr: 'pipe' });
    expect(ran.stdout.toString()).toContain('auth_failed');
    expect(readFileSync(seen, 'utf8')).toBe(`own nothing ${user}`);
    expect([existsSync(mark), ran.stderr.toString()]).toEqual([false, '']);
  }, 60_000);
});
