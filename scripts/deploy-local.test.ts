import { afterAll, describe, expect, it } from 'bun:test';
import { existsSync, mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { compileCommand } from './deploy-local.ts';

/* A small program, made with the command of the local deploy, in a folder that has settings files of Bun. */

const LIMIT_MS = 120_000;
const root = realpathSync(mkdtempSync(join(tmpdir(), 'deploy-local-settings-')));
afterAll(() => rmSync(root, { recursive: true, force: true }));

describe('a program of the local deploy', () => {
  it(
    'starts no code and takes no variable from the settings files of the folder where it starts',
    () => {
      const [start, mark] = [join(root, 'start'), join(root, 'mark')];
      const program = join(root, process.platform === 'win32' ? 'program.exe' : 'program');
      mkdirSync(start);
      writeFileSync(join(start, 'mark.js'), `require('node:fs').writeFileSync(${JSON.stringify(mark)}, 'read');`);
      writeFileSync(join(start, 'bunfig.toml'), 'preload = ["./mark.js"]\n');
      writeFileSync(join(start, '.env'), 'DEPLOY_LOCAL_TEST=read\n');
      writeFileSync(join(root, 'entry.ts'), "console.log(process.env['DEPLOY_LOCAL_TEST'] ?? 'nothing');");
      const [, ...build] = compileCommand(join(root, 'entry.ts'), program);
      expect(Bun.spawnSync([process.execPath, ...build], { cwd: root, stdout: 'ignore', stderr: 'inherit' }).exitCode).toBe(0);
      const ran = Bun.spawnSync([program], { cwd: start, stderr: 'inherit' });
      expect([ran.stdout.toString().trim(), existsSync(mark)]).toEqual(['nothing', false]);
    },
    LIMIT_MS
  );
});
