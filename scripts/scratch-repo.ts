import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';

// A throwaway git repository for the tests of the CI gate scripts. Every git call and every script
// runs with the GIT_* variables taken out of the environment: the pre-push hook runs the suite with
// GIT_DIR set, and a gate script handed that variable would act on the real repository instead.

export type Ran = { readonly code: number; readonly out: string; readonly err: string };

export type ScratchRepo = {
  readonly dir: string;
  // Writes a file, its folders included.
  readonly write: (path: string, text: string) => void;
  // Commits the whole tree with this message, as this author, and answers the commit's id.
  readonly commit: (message: string, author?: string) => string;
  readonly git: (args: ReadonlyArray<string>) => string;
  // Runs a command in the repository, with these variables added to the cleaned environment.
  readonly run: (argv: ReadonlyArray<string>, env?: Readonly<Record<string, string>>) => Ran;
};

export const SCRIPTS = import.meta.dir;

// Git and the gates spawn several processes each; Windows needs more than the 5 seconds Bun gives.
export const SCRATCH_REPO_MS = 60_000;

const cleanEnv = (): Record<string, string | undefined> => Object.fromEntries(Object.entries(process.env).filter(([key]) => !key.startsWith('GIT_')));

const spawn = (dir: string, argv: ReadonlyArray<string>, env: Readonly<Record<string, string>>): Ran => {
  const ran = Bun.spawnSync([...argv], { cwd: dir, env: { ...cleanEnv(), ...env } });
  return { code: ran.exitCode, out: ran.stdout.toString(), err: ran.stderr.toString() };
};

const IDENTITY = ['-c', 'user.name=fixture', '-c', 'user.email=fixture@example.invalid', '-c', 'commit.gpgsign=false'];

const open = (dir: string): ScratchRepo => {
  const git = (args: ReadonlyArray<string>): string => spawn(dir, ['git', ...IDENTITY, ...args], {}).out.trim();
  return {
    dir,
    git,
    write: (path, text) => {
      mkdirSync(dirname(join(dir, path)), { recursive: true });
      writeFileSync(join(dir, path), text);
    },
    commit: (message, author = 'fixture <fixture@example.invalid>') => {
      git(['add', '-A']);
      git(['commit', '-q', '--allow-empty', '--author', author, '-m', message]);
      return git(['rev-parse', 'HEAD']);
    },
    run: (argv, env = {}) => spawn(dir, argv, env),
  };
};

export const inScratchRepo = (scenario: (repo: ScratchRepo) => void): void => {
  const dir = mkdtempSync(join(tmpdir(), 'gate-'));
  try {
    const repo = open(dir);
    repo.git(['init', '-q', '-b', 'main']);
    scenario(repo);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
};
