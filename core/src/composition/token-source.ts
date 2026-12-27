import { createEnvSharePointTokenSource } from '../infra/env-token-source-sharepoint.ts';
import { createEnvTokenSource } from '../infra/env-token-source.ts';
import { createHelperTokenSource } from '../infra/helper-token-source.ts';
import { resolveAuthPaths } from '../infra/auth-paths.ts';
import { locateTokenHelper, tokenHelperLocatorPath } from '../infra/token-helper-locator.ts';
import type { SecondaryTokenCommands } from '../infra/token-source-needed-by.ts';
import { NO_SECONDARY_TOKEN_COMMANDS, withNeededBy } from '../infra/token-source-needed-by.ts';
import { startingAtScript } from '../infra/start-folder.ts';
import { runTokenHelper } from '../infra/token-helper-run.ts';
import type { FileExistence, FileSystem } from '../use-cases/ports/filesystem.ts';
import type { ProcessRunner } from '../use-cases/ports/process-runner.ts';
import type { SharePointTokenSource } from '../use-cases/ports/sharepoint-token-source.ts';
import type { TokenSource } from '../use-cases/ports/token-source.ts';

export type EnvThenHelperOptions = {
  readonly env: Readonly<Record<string, string | undefined>>;
  readonly home: string;
  readonly fs: Pick<FileSystem, 'readJson' | 'readBytes'> & FileExistence;
  readonly runner: ProcessRunner;
  readonly interactive: boolean;
  // The commands of this package that need each secondary token, added to a
  // failure of that token after auth's own remedy. None when omitted.
  readonly neededBy?: SecondaryTokenCommands;
  // This process's platform and runtime unless a test names others.
  readonly platform?: string;
  readonly execPath?: string;
};

/**
 * What a program that uses the library of read or write can choose for its
 * token source.
 *
 * `interactive` says if a person is at the terminal of the program. With
 * `false`, the token helper of the auth package gets no terminal: it opens no
 * browser, it waits for no person, and it stops after 90 seconds at most. A
 * token that it cannot renew alone is then an error (`not_authenticated` or
 * `secondary_token_unavailable`). With `true`, the helper gets the terminal of
 * the program, and can open a browser if that terminal is a TTY. When the
 * program does not say, the value is `process.stdin.isTTY === true`.
 */
export type TokenSourceOptions = { readonly interactive?: boolean };

const helperSource = (options: EnvThenHelperOptions): TokenSource & SharePointTokenSource => {
  const { env, fs, interactive } = options;
  const runner = startingAtScript(options.runner, process.cwd(), env);
  const locatorPath = tokenHelperLocatorPath(resolveAuthPaths(options.home, env));
  const platform = options.platform ?? process.platform;
  const execPath = options.execPath ?? process.execPath;
  const locate = (): ReturnType<typeof locateTokenHelper> => locateTokenHelper({ env, locatorPath, fs, platform, execPath });
  return createHelperTokenSource({ ask: (request) => runTokenHelper({ locate, runner, interactive }, request) });
};

// The package split's token source for read and write: a tier's environment
// variable when it is set, otherwise the token helper wherever it is found.
// The single package uses it for every bearer too (D1 of phase 4).
export const createEnvThenHelperTokenSource = (options: EnvThenHelperOptions): TokenSource =>
  withNeededBy(createEnvTokenSource(options.env, helperSource(options)), options.neededBy ?? NO_SECONDARY_TOKEN_COMMANDS);

// SharePoint tokens, the same way: the variable when it is set, otherwise the
// helper. A source of its own, so the one above, which read and write give to
// a library caller, keeps its four members. The two never ask the helper for
// the same token, so they share no run and no kept answer.
export const createEnvThenHelperSharePointTokenSource = (options: Omit<EnvThenHelperOptions, 'neededBy'>): SharePointTokenSource =>
  createEnvSharePointTokenSource(options.env, helperSource(options));
