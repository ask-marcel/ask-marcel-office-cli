import { homedir } from 'node:os';
import type { FetchFn, TokenLadder } from '../infra/auth.ts';
import { createAuthLadder } from '../infra/auth.ts';
import type { AuthPaths } from '@ask-marcel/office-core/infra/auth-paths.ts';
import type { createBrowserAuth } from '../infra/browser-auth.ts';
import type { TokenCacheLock } from '../infra/token-cache-lock.ts';
import { resolveAuthPaths } from '@ask-marcel/office-core/infra/auth-paths.ts';
import { createBunFileSystem } from '@ask-marcel/office-core/infra/filesystem-bun.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { tokenHelperLocatorPath } from '@ask-marcel/office-core/infra/token-helper-locator.ts';
import type { NameSource } from '@ask-marcel/office-core/use-cases/commands/bin-names.ts';
import { fillNamesIn } from '@ask-marcel/office-core/use-cases/commands/bin-names.ts';
import * as token from '../use-cases/commands/token.ts';
import type { TokenArgs } from '../use-cases/commands/token-args.ts';
import { parseTokenArgs } from '../use-cases/commands/token-args.ts';
import type { AtomicFileWrites, FileSystem } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { Logger } from '@ask-marcel/office-core/use-cases/ports/logger.ts';
import type { TokenIssuer } from '../use-cases/ports/token-issuer.ts';
import { AUTH_PACKAGE_NAMES } from './auth-package-names.ts';

/*
 * The `token` helper: `token --tier <tier> [--tenant <guid> | --host <host>]
 * [--reject <fingerprint>]` prints one JSON line on stdout, the token or why there is none, and exits 0
 * (a token), 1 (none) or 2 (arguments refused). Read and write will spawn it for
 * their bearers (docs/plans/2026-10-01-package-split.md, Token protocol).
 *
 * It starts on its own small entry (src/token.ts, dist/token.js), so it loads no
 * commander, no winston, no update notifier and no output renderer: the line is
 * written here. The ladder that may open a browser is imported only when a
 * person is at the terminal and asks for the basic or elevated tier; every other
 * request, and every replay, runs on the headless ladder and fails fast.
 */

// Where the helper lives, written next to the token cache on every run so read
// and write can spawn it without PATH: `execPath entry` for a bin that runs
// from a script, `execPath token` for a compiled bin. Holds no secret.
export type TokenHelperLocation =
  | { readonly execPath: string; readonly entry: string; readonly version: string }
  | { readonly execPath: string; readonly compiled: true; readonly version: string };

const LOCATION_KEYS = ['execPath', 'entry', 'compiled', 'version'] as const;

export type BrowserLadderOptions = {
  readonly cachePath: string;
  readonly browserProfileDir: string;
  readonly logger: Logger;
  readonly fs: FileSystem & AtomicFileWrites;
  readonly tier: 'basic' | 'elevated';
  readonly interactive: boolean;
  readonly lock?: TokenCacheLock;
  // Production launches Playwright; a test records which capture was asked for.
  readonly createBrowser?: typeof createBrowserAuth;
};

// `argv` is what follows the entry (or the `token` word). The rest default to
// this process; tests pass a virtual home, file system and printer.
export type TokenHelperDeps = {
  readonly argv: ReadonlyArray<string>;
  readonly location: TokenHelperLocation;
  readonly home?: string;
  readonly env?: Readonly<Record<string, string | undefined>>;
  readonly interactive?: boolean;
  readonly fs?: FileSystem & AtomicFileWrites;
  readonly print?: (line: string) => void;
  // The names in the text of a failure: those of this package, or of a program that holds it.
  readonly names?: NameSource;
  readonly fetchFn?: FetchFn;
  readonly lock?: TokenCacheLock;
  readonly createBrowser?: typeof createBrowserAuth;
  readonly browserLadder?: (options: BrowserLadderOptions) => Promise<TokenLadder>;
};

const ISSUED = 0;
const NOT_ISSUED = 1;
const MISUSED = 2;

// The helper logs nothing: stdout carries its one line and nothing else.
const ignore = (): void => undefined;
const SILENT: Logger = { info: ignore, warn: ignore, error: ignore };

const writeStdout = (line: string): void => {
  process.stdout.write(line);
};

// The file is read as whatever it holds: `null`, a number or an array left by
// hand or by another tool is a stale locator, never a crash. Each key of the
// two forms is compared, so a change of form is a change of location.
const sameLocation = (a: unknown, b: TokenHelperLocation): boolean => {
  if (typeof a !== 'object' || a === null) return false;
  const held = a as Partial<Record<(typeof LOCATION_KEYS)[number], unknown>>;
  const wanted = b as Partial<Record<(typeof LOCATION_KEYS)[number], unknown>>;
  return LOCATION_KEYS.every((key) => held[key] === wanted[key]);
};

// Best effort: a home the helper cannot write to costs the locator, not the token.
export const recordTokenHelperLocation = async (fs: FileSystem & AtomicFileWrites, path: string, location: TokenHelperLocation): Promise<void> => {
  const current = await fs.readJson<unknown>(path);
  if (current.ok && sameLocation(current.value, location)) return;
  await fs.writeTextAtomic(path, JSON.stringify(location), 0o600);
};

const loadBrowserLadder = async (options: BrowserLadderOptions): Promise<TokenLadder> => {
  const { createAuthManager } = await import('../infra/auth-browser.ts');
  const { cachePath, browserProfileDir, logger, fs, tier, interactive, lock, createBrowser } = options;
  return createAuthManager({
    cachePath,
    browserProfileDir,
    logger,
    fs,
    interactive,
    lock,
    createBrowser,
    acquireBasicViaBrowser: tier === 'basic',
    recaptureElevatedViaBrowser: tier === 'elevated',
    recaptureSecondaryViaBrowser: false,
  });
};

// A browser only for a person at the terminal, only for the two tiers that a
// browser renews, and never for a replay. Either ladder knows whether a person
// is there, so it waits for a held lock as long as a sign-in may take.
const issuerFor = async (deps: TokenHelperDeps, paths: AuthPaths, fs: FileSystem & AtomicFileWrites, args: TokenArgs): Promise<TokenIssuer> => {
  const interactive = deps.interactive ?? process.stdin.isTTY === true;
  const base = { cachePath: paths.tokenCache, browserProfileDir: paths.browserProfile, logger: SILENT, fs, interactive, lock: deps.lock };
  const { tier } = args.request;
  if (interactive && args.rejected === undefined && (tier === 'basic' || tier === 'elevated'))
    return (deps.browserLadder ?? loadBrowserLadder)({ ...base, tier, createBrowser: deps.createBrowser });
  return createAuthLadder({ ...base, fetchFn: deps.fetchFn });
};

export const runTokenHelper = async (deps: TokenHelperDeps): Promise<number> => {
  const fs = deps.fs ?? (typeof globalThis.Bun === 'undefined' ? createNodeFileSystem() : createBunFileSystem());
  const print = deps.print ?? writeStdout;
  const paths = resolveAuthPaths(deps.home ?? homedir(), deps.env ?? process.env);
  await recordTokenHelperLocation(fs, tokenHelperLocatorPath(paths), deps.location);
  // A failure line's message and remedy name the auth bin through its
  // placeholder (bin-names.ts); the helper is the auth package's. Filled before the
  // JSON is made: a name can be a quoted path of Windows.
  const failure = (line: unknown): string => `${JSON.stringify(fillNamesIn(line, deps.names ?? AUTH_PACKAGE_NAMES))}\n`;
  const args = parseTokenArgs(deps.argv);
  if (!args.ok) {
    print(failure(args.error));
    return MISUSED;
  }
  const line = await token.execute(await issuerFor(deps, paths, fs, args.value), args.value);
  print(line.ok ? `${JSON.stringify(line.value)}\n` : failure(line.error));
  return line.ok ? ISSUED : NOT_ISSUED;
};
