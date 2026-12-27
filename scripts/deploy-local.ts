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
 *   3. `bun build --compile` of auth, read and write into a temporary folder in
 *      <out-dir>, and one `--version` of each program, which must be the version
 *      of its package. Playwright stays outside the auth program, because a
 *      compiled program cannot hold it: a browser sign-in needs an install, not
 *      this program. A program reads no settings file of Bun in the folder where
 *      it starts;
 *   4. scripts/facade-bundle.ts, which packs the facade into the same folder;
 *   5. only now, the programs and the tarball move to <out-dir>, one after
 *      another, so a build or a check that fails leaves the old ones there. A
 *      move that fails (Windows does not replace a program that runs now) can
 *      leave new and old files together: stop the program and run again;
 *   6. with --global, `bun add -g` of the tarball.
 *
 * The first step that fails ends the run. The last line gives the number of
 * steps and of failures, and the exit code is 0 only with no failure. No step
 * signs in, reads a tenant or touches ~/.ask-marcel: a program runs with a
 * temporary home.
 *
 *   --selftest  proves that a failed step and a wrong version end the run with
 *               one failure and change nothing, that nothing is installed without
 *               --global, that the files move together, and that a program that
 *               we compiled gets the temporary home. It runs no step of a deploy.
 */

import { mkdirSync, mkdtempSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { FACADE, PACKAGES, ROOT, readManifest } from './facade-bundle.ts';

type Outcome = { readonly exitCode: number; readonly stdout: string };
type Move = { readonly from: string; readonly to: string };
type Step = {
  readonly name: string;
  readonly cmd: ReadonlyArray<string>;
  readonly cwd: string;
  readonly prints?: string;
  readonly moves?: Move;
};
type Complain = (line: string) => void;
type Runner = (step: Step) => Outcome;
type Program = {
  readonly folder: string;
  readonly bin: string;
  readonly version: string;
};

const suffix = process.platform === 'win32' ? '.exe' : '';

// A program starts in any folder of the user, and reads no settings file of Bun there.
const NO_SETTINGS = ['--no-compile-autoload-bunfig', '--no-compile-autoload-dotenv', '--no-compile-autoload-package-json', '--no-compile-autoload-tsconfig'];

/** The command that makes one program with the Bun runtime inside. */
export const compileCommand = (entry: string, program: string): ReadonlyArray<string> => ['bun', 'build', '--compile', ...NO_SETTINGS, '--external', 'playwright', entry, '--outfile', program];

const programSteps = (outDir: string, { folder, bin, version }: Program): ReadonlyArray<Step> => {
  const program = join(outDir, `${bin}${suffix}`);
  return [
    { name: `compile ${bin}`, cmd: compileCommand('src/main.ts', program), cwd: join(ROOT, folder) },
    {
      name: `${bin} --version is ${version}`,
      cmd: [program, '--version'],
      cwd: outDir,
      prints: version,
    },
  ];
};

// `staging` gets every new file, and `outDir` gets them in one step after the last check.
export const deploySteps = (outDir: string, staging: string, programs: ReadonlyArray<Program>, tarball: string, install: boolean): ReadonlyArray<Step> => [
  ...[...PACKAGES, FACADE].map((folder) => ({
    name: `build ${folder}`,
    cmd: ['bun', 'run', 'build'],
    cwd: join(ROOT, folder),
  })),
  {
    name: 'packed check of the facade',
    cmd: ['bun', 'run', 'check:packed'],
    cwd: join(ROOT, FACADE),
  },
  ...programs.flatMap((program) => programSteps(staging, program)),
  {
    name: 'pack the facade',
    cmd: ['bun', 'scripts/facade-bundle.ts', staging],
    cwd: ROOT,
  },
  {
    name: `move the files to ${outDir}`,
    cmd: ['mv', `${staging}/*`, outDir],
    cwd: outDir,
    moves: { from: staging, to: outDir },
  },
  ...(install
    ? [
        {
          name: 'install the facade',
          cmd: ['bun', 'add', '-g', join(outDir, tarball)],
          cwd: outDir,
        },
      ]
    : []),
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

// A rename in one folder tree replaces a program that runs now on Linux and macOS.
// Windows refuses it: then the step fails and says so, and the files that moved
// before it stay.
const moveAll = ({ from, to }: Move, complain: Complain): Outcome => {
  try {
    for (const file of readdirSync(from)) renameSync(join(from, file), join(to, file));
    return { exitCode: 0, stdout: '' };
  } catch (e) {
    complain(`deploy-local: ${e instanceof Error ? e.message : String(e)}`);
    return { exitCode: 1, stdout: '' };
  }
};

const spawnIn =
  (home: string, complain: Complain = (line) => console.error(line)): Runner =>
  (step) => {
    if (step.moves !== undefined) return moveAll(step.moves, complain);
    const own = step.prints !== undefined;
    const proc = Bun.spawnSync([...step.cmd], {
      cwd: step.cwd,
      stdout: 'pipe',
      stderr: 'inherit',
      ...(own ? { env: isolated(home) } : {}),
    });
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

// The move on real files: a new file over an old one, and one that was not there.
const movesTogether = (): boolean => {
  const to = mkdtempSync(join(tmpdir(), 'deploy-local-move-'));
  try {
    const from = join(to, 'new');
    mkdirSync(from);
    writeFileSync(join(to, 'read'), 'old');
    writeFileSync(join(from, 'read'), 'new');
    writeFileSync(join(from, 'write'), 'new');
    const step = { name: 'move', cmd: [], cwd: to, moves: { from, to } };
    const missing = { ...step, moves: { from: join(to, 'absent'), to } };
    const complaints: string[] = [];
    const run = spawnIn(to, (line) => complaints.push(line));
    if (!passed(step, run(step))) return false;
    const texts = ['read', 'write'].map((file) => readFileSync(join(to, file), 'utf8'));
    return texts.join() === 'new,new' && run(missing).exitCode === 1 && complaints.length === 1;
  } finally {
    rmSync(to, { recursive: true, force: true });
  }
};

// A real child process says which home it got, and how many of our variables.
const isolates = (): boolean => {
  const home = join(tmpdir(), 'deploy-local-a-home');
  const says = "console.log([process.env.HOME, process.env.USERPROFILE, Object.keys(process.env).filter((name) => name.startsWith('ASKMARCEL_')).length].join(' '))";
  process.env['ASKMARCEL_DEPLOY_SELFTEST'] = 'set';
  const step: Step = {
    name: 'home',
    cmd: [process.execPath, '-e', says],
    cwd: ROOT,
    prints: `${home} ${home} 0`,
  };
  const outcome = spawnIn(home)(step);
  delete process.env['ASKMARCEL_DEPLOY_SELFTEST'];
  return passed(step, outcome);
};

const selftest = async (): Promise<number> => {
  const programs = await Promise.all(PACKAGES.map(programOf));
  const versions = new Map(programs.map(({ bin, version }) => [bin, version]));
  const good: Runner = (step) => ({
    exitCode: 0,
    stdout: `${step.prints ?? 'any text'}\n`,
  });
  const attempt = (
    install: boolean,
    run: Runner
  ): {
    readonly code: number;
    readonly ran: ReadonlyArray<string>;
    readonly last: string;
  } => {
    const ran: string[] = [];
    const lines: string[] = [];
    const record: Runner = (step) => {
      ran.push([step.name, ...step.cmd].join(' '));
      return run(step);
    };
    const code = deploy(deploySteps('/out', '/out/new', programs, 'facade.tgz', install), record, (line) => lines.push(line));
    return { code, ran, last: lines.at(-1) ?? '' };
  };
  const failing =
    (name: string): Runner =>
    (step) =>
      step.name === name ? { exitCode: 1, stdout: '' } : good(step);
  const fine = attempt(false, good);
  const installed = attempt(true, good);
  const broken = attempt(true, failing('build read'));
  const unpacked = attempt(true, failing('packed check of the facade'));
  const old = attempt(true, (step) => (step.prints === undefined ? good(step) : { exitCode: 0, stdout: '0.0.0\n' }));
  const installs = ({ ran }: { readonly ran: ReadonlyArray<string> }): boolean => ran.some((step) => step.includes('add -g'));
  const moved = ({ ran }: { readonly ran: ReadonlyArray<string> }): boolean => ran.some((step) => step.includes('mv '));
  const early = fine.ran.slice(
    0,
    fine.ran.findIndex((step) => step.includes('mv '))
  );
  const last = attempt(true, failing('pack the facade'));
  const cases = [
    {
      name: 'a run with no failure says so',
      passed: fine.code === 0 && fine.last === `deploy-local: ${fine.ran.length} steps, 0 failures`,
    },
    {
      name: 'each package is built, compiled and asked for its version',
      passed: versions.size === 3 && fine.ran.length === 4 + 1 + 2 * versions.size + 2,
    },
    { name: 'nothing is installed without --global', passed: !installs(fine) },
    {
      name: '--global installs in the last step only',
      passed: installed.code === 0 && (installed.ran.at(-1) ?? '').includes('add -g /out') && installed.ran.filter((step) => step.includes('add -g')).length === 1,
    },
    {
      name: 'a failed build ends the run',
      passed: broken.code === 1 && broken.ran.length === 2 && broken.last.includes('1 failure') && !installs(broken) && !moved(broken),
    },
    {
      name: 'a failed packed check ends the run before the install',
      passed: unpacked.code === 1 && !installs(unpacked) && !moved(unpacked),
    },
    {
      name: 'a program of another version ends the run before the install',
      passed: old.code === 1 && !installs(old) && !moved(old),
    },
    {
      name: 'a failed pack leaves the old files',
      passed: last.code === 1 && !installs(last) && !moved(last),
    },
    {
      name: 'the programs and the tarball are made in the temporary folder',
      passed: early.filter((step) => step.includes('/out')).length === 7 && early.every((step) => !step.includes('/out') || step.includes(join('/out/new'))),
    },
    {
      name: 'the move puts each new file over the old one',
      passed: movesTogether(),
    },
    {
      name: 'a program that we compiled gets the temporary home and none of our variables',
      passed: isolates(),
    },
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
  const staging = mkdtempSync(join(outDir, '.new-'));
  try {
    const facade = await readManifest(FACADE);
    const programs = await Promise.all(PACKAGES.map(programOf));
    const steps = deploySteps(outDir, staging, programs, `${facade.name}-${facade.version}-local.tgz`, install);
    return deploy(steps, spawnIn(home), (line) => console.log(line));
  } finally {
    rmSync(home, { recursive: true, force: true });
    rmSync(staging, { recursive: true, force: true });
  }
};

if (import.meta.main) process.exit(await main(process.argv.slice(2)));
