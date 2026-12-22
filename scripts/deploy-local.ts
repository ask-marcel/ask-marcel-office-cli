#!/usr/bin/env bun
/*
 * The local deploy: builds, checks and packs the code of this checkout, and
 * compiles the three programs. Run it from any folder after a change of
 * package source has landed, so that the programs you run are not the old ones:
 *
 *   bun scripts/deploy-local.ts <out-dir>           writes the tarball of the facade and the programs
 *   bun scripts/deploy-local.ts <out-dir> --global  then installs that tarball with `bun add -g`
 *
 * The steps, each a command that you can run by hand:
 *
 *   1. `bun run build` in auth/, read/, write/ and cli/;
 *   2. `bun run check:packed` in cli/: installs the packed facade in a clean
 *      consumer and runs each bin, with a temporary home;
 *   3. `bun build --compile` of auth, read and write into <out-dir>, and one
 *      `--version` of each program, which must be the version of its package.
 *      Playwright stays outside the auth program, because a compiled program
 *      cannot hold it: a browser sign-in needs an install, not this program;
 *   4. scripts/facade-bundle.ts, last, so that --global replaces an install only
 *      when every check has passed.
 *
 * The first step that fails ends the run. The last line gives the number of
 * steps and of failures, and the exit code is 0 only with no failure. No step
 * signs in, reads a tenant or touches ~/.ask-marcel: a program runs with a
 * temporary home.
 *
 *   --selftest  proves that a failed step and a wrong version end the run with
 *               one failure, and that nothing is installed without --global or
 *               after a failure, without running any command.
 */

import { mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { FACADE, PACKAGES, ROOT, readManifest } from './facade-bundle.ts';

type Outcome = { readonly exitCode: number; readonly stdout: string };
type Step = { readonly name: string; readonly cmd: ReadonlyArray<string>; readonly cwd: string; readonly prints?: string };
type Runner = (step: Step) => Outcome;
type Program = { readonly folder: string; readonly bin: string; readonly version: string };

const suffix = process.platform === 'win32' ? '.exe' : '';

const programSteps = (outDir: string, { folder, bin, version }: Program): ReadonlyArray<Step> => {
  const program = join(outDir, `${bin}${suffix}`);
  const compile = ['bun', 'build', '--compile', '--external', 'playwright', 'src/main.ts', '--outfile', program];
  return [
    { name: `compile ${bin}`, cmd: compile, cwd: join(ROOT, folder) },
    { name: `${bin} --version is ${version}`, cmd: [program, '--version'], cwd: outDir, prints: version },
  ];
};

export const deploySteps = (outDir: string, programs: ReadonlyArray<Program>, install: boolean): ReadonlyArray<Step> => [
  ...[...PACKAGES, FACADE].map((folder) => ({ name: `build ${folder}`, cmd: ['bun', 'run', 'build'], cwd: join(ROOT, folder) })),
  { name: 'packed check of the facade', cmd: ['bun', 'run', 'check:packed'], cwd: join(ROOT, FACADE) },
  ...programs.flatMap((program) => programSteps(outDir, program)),
  {
    name: install ? 'pack and install the facade' : 'pack the facade',
    cmd: ['bun', 'scripts/facade-bundle.ts', outDir, ...(install ? ['--global'] : [])],
    cwd: ROOT,
  },
];

const passed = (step: Step, { exitCode, stdout }: Outcome): boolean => exitCode === 0 && (step.prints === undefined || stdout.trim() === step.prints);

// Runs the steps in order up to the first failure, and gives the exit code.
const deploy = (steps: ReadonlyArray<Step>, run: Runner, say: (line: string) => void): number => {
  for (const [index, step] of steps.entries()) {
    const done = passed(step, run(step));
    say(`${done ? 'ok  ' : 'FAIL'} ${step.name}`);
    if (done) continue;
    say(`deploy-local: stopped at step ${index + 1} of ${steps.length}, 1 failure. Run it by hand in ${step.cwd}: ${step.cmd.join(' ')}`);
    return 1;
  }
  say(`deploy-local: ${steps.length} steps, 0 failures`);
  return 0;
};

// A program that we compiled gets an empty home and none of our variables, so
// it records no token helper over the one in use. The other steps get the
// environment as it is: `bun add -g` needs the real home.
const isolated = (home: string): Record<string, string> => ({
  ...Object.fromEntries(Object.entries(process.env).flatMap(([name, value]) => (value === undefined || name.startsWith('ASKMARCEL_') ? [] : [[name, value]]))),
  HOME: home,
  USERPROFILE: home,
  NO_UPDATE_NOTIFIER: '1',
});

const spawnIn =
  (home: string): Runner =>
  (step) => {
    const own = step.prints !== undefined;
    const proc = Bun.spawnSync([...step.cmd], { cwd: step.cwd, stdout: 'pipe', stderr: 'inherit', ...(own ? { env: isolated(home) } : {}) });
    const stdout = proc.stdout.toString();
    if (!own) process.stderr.write(stdout);
    return { exitCode: proc.exitCode, stdout };
  };

const programOf = async (folder: string): Promise<Program> => {
  const manifest = await readManifest(folder);
  const bin = Object.keys(manifest.bin ?? {})[0];
  if (bin === undefined) throw new Error(`deploy-local: ${folder}/package.json names no bin`);
  return { folder, bin, version: manifest.version };
};

const selftest = async (): Promise<number> => {
  const programs = await Promise.all(PACKAGES.map(programOf));
  const versions = new Map(programs.map(({ bin, version }) => [bin, version]));
  const good: Runner = (step) => ({ exitCode: 0, stdout: `${step.prints ?? 'any text'}\n` });
  const attempt = (install: boolean, run: Runner): { readonly code: number; readonly ran: ReadonlyArray<string>; readonly last: string } => {
    const ran: string[] = [];
    const lines: string[] = [];
    const record: Runner = (step) => {
      ran.push([step.name, ...step.cmd].join(' '));
      return run(step);
    };
    const code = deploy(deploySteps('/out', programs, install), record, (line) => lines.push(line));
    return { code, ran, last: lines.at(-1) ?? '' };
  };
  const failing = (name: string): Runner => (step) => (step.name === name ? { exitCode: 1, stdout: '' } : good(step));
  const fine = attempt(false, good);
  const installed = attempt(true, good);
  const broken = attempt(true, failing('build read'));
  const unpacked = attempt(true, failing('packed check of the facade'));
  const old = attempt(true, (step) => (step.prints === undefined ? good(step) : { exitCode: 0, stdout: '0.0.0\n' }));
  const installs = ({ ran }: { readonly ran: ReadonlyArray<string> }): boolean => ran.some((step) => step.includes('--global'));
  const cases = [
    { name: 'a run with no failure says so', passed: fine.code === 0 && fine.last === `deploy-local: ${fine.ran.length} steps, 0 failures` },
    { name: 'each package is built, compiled and asked for its version', passed: versions.size === 3 && fine.ran.length === 4 + 1 + 2 * versions.size + 1 },
    { name: 'nothing is installed without --global', passed: !installs(fine) },
    { name: '--global installs in the last step only', passed: installed.code === 0 && (installed.ran.at(-1) ?? '').includes('--global') && installed.ran.filter((step) => step.includes('--global')).length === 1 },
    { name: 'a failed build ends the run', passed: broken.code === 1 && broken.ran.length === 2 && broken.last.includes('1 failure') && !installs(broken) },
    { name: 'a failed packed check ends the run before the install', passed: unpacked.code === 1 && !installs(unpacked) },
    { name: 'a program of another version ends the run before the install', passed: old.code === 1 && !installs(old) },
  ];
  const failed = cases.filter((each) => !each.passed);
  for (const each of failed) console.error(`deploy-local: SELFTEST FAILED, ${each.name}`);
  if (failed.length > 0) return 1;
  console.log(`deploy-local: selftest passed (${cases.map((each) => each.name).join('; ')}).`);
  return 0;
};

const main = async (args: ReadonlyArray<string>): Promise<number> => {
  if (args.length === 1 && args[0] === '--selftest') return selftest();
  const install = args.includes('--global');
  const [target, ...more] = args.filter((arg) => arg !== '--global');
  if (target === undefined || target.startsWith('-') || more.length > 0) {
    console.error('usage: bun scripts/deploy-local.ts <out-dir> [--global] | --selftest');
    return 2;
  }
  const outDir = resolve(target);
  mkdirSync(outDir, { recursive: true });
  const home = mkdtempSync(join(tmpdir(), 'deploy-local-home-'));
  try {
    return deploy(deploySteps(outDir, await Promise.all(PACKAGES.map(programOf)), install), spawnIn(home), (line) => console.log(line));
  } finally {
    rmSync(home, { recursive: true, force: true });
  }
};

if (import.meta.main) process.exit(await main(process.argv.slice(2)));
