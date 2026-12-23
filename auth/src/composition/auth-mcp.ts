/*
 * The tools of the auth package's MCP server: `login` and `status`
 * (docs/plans/2026-10-01-package-split.md). `auth-server.ts` gives them to its
 * own `McpServer`; the read and write gateways (on core's `mcp-shell.ts`) do
 * not have them. Like every MCP module, nothing here writes to stdout: a
 * tool returns its text.
 */
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { z } from 'zod';
import type { AuthLadder, LoginAuthFactory } from '../infra/auth.ts';
import { renderToString } from '@ask-marcel/office-core/presenter/render-to-string.ts';
import type { NameSource } from '@ask-marcel/office-core/use-cases/commands/bin-names.ts';
import { fillNames, fillNamesIn } from '@ask-marcel/office-core/use-cases/commands/bin-names.ts';
import * as keepAlive from '../use-cases/commands/keep-alive.ts';
import * as login from '../use-cases/commands/login.ts';
import { buildLoginSummary, SESSION_CANNOT_RENEW_CODE, SESSION_CANNOT_RENEW_MESSAGE } from '../use-cases/commands/login-status.ts';
import * as status from '../use-cases/commands/status.ts';
import { errText, okText } from '@ask-marcel/office-core/composition/mcp-shell.ts';
import { toolInput } from '@ask-marcel/office-core/composition/mcp-tool-input.ts';

type AuthToolsDeps = {
  readonly auth: AuthLadder;
  /**
   * Builds the AuthManager for an interactive `login` run (it may recapture
   * secondary tokens via the browser, unlike the command-path `auth`). Mirrors
   * `auth-cli.ts`: when omitted (tests), the login tool falls back to `auth`.
   */
  readonly makeLoginAuth?: LoginAuthFactory;
  /** The package the tools are part of: its bins fill the placeholders of their text. */
  readonly names: NameSource;
};

const addAuthTools = (server: McpServer, deps: AuthToolsDeps): void => {
  const { auth, names } = deps;
  const failText = (message: string, code?: string, source?: 'cli'): CallToolResult => errText(message, code, source, undefined, names);
  const runKeepAlive = async (loginAuth: AuthLadder): Promise<CallToolResult> => {
    const kept = await keepAlive.execute(loginAuth);
    if (kept.ok) return okText(renderToString(fillNamesIn(kept.value, names), 'text'));
    return kept.error.type === 'auth_cancelled' ? failText('Authentication cancelled') : failText(kept.error.message, kept.error.code);
  };
  server.registerTool(
    'login',
    {
      title: 'Sign in to Microsoft 365',
      description: fillNames(
        "Authenticate via the Teams web client (cached token -> refresh -> browser). Opens a browser window on this machine when it needs one. Run this when a command fails with an auth error: the elevated (M365) token lapses roughly hourly and only a browser can recapture it. SLOW BY NATURE — a browser sign-in measured 37-64 seconds even with no MFA prompt, which straddles the 60s default MCP tool timeout, so this call may time out. If it does, the sign-in often completed anyway: re-run your original command before calling login again. Raise MCP_TOOL_TIMEOUT (or your client's equivalent) to ~300000 to avoid it. First-time setup, where an MFA prompt adds minutes, is better done in a terminal: `{auth-bin} login`.",
        names
      ),
      inputSchema: toolInput({
        force: z
          .boolean()
          .optional()
          .describe(
            'Ignore the cache and re-capture every token via the browser. A plain login already recaptures the elevated token when it is missing and leaves the browser session alone; force clears that session first, which deletes the 90-day "Stay signed in" cookie and usually forces the user to enter their password. Use it only when a tier is stuck after a plain login.'
          ),
        renew: z
          .boolean()
          .optional()
          .describe(
            'Start a new sign-in session before the current one ends. Microsoft limits the session to about 24 hours after the browser sign-in, and status shows its end as session.endsAt. It re-captures every token and a new refresh token in the browser and keeps the browser cookies, so it usually asks for no password. A plain login opens no browser while the session is good. With force, force wins.'
          ),
        keepAlive: z
          .boolean()
          .optional()
          .describe(
            'Keep the sign-in alive, for a program or a scheduled job. While the sign-in session has more than 2 hours left and its tokens renew, it does nothing. Else it starts a new session in a browser window that closes by itself (the browser cookies are kept), and it waits for no person. It fails with sign_in_needs_person when Microsoft asks for the password or the second factor: then tell the user, and call login with renew. With force or renew, that option wins.'
          ),
      }),
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true },
    },
    async ({ force, renew, keepAlive: keepsAlive }): Promise<CallToolResult> => {
      const loginAuth = deps.makeLoginAuth ? deps.makeLoginAuth() : auth;
      if (keepAlive.isAskedFor({ force, renew, keepAlive: keepsAlive })) return runKeepAlive(loginAuth);
      const result = await login.execute(loginAuth, { force: force ?? false, renew: renew ?? false });
      if (!result.ok) return failText(result.error.type === 'auth_cancelled' ? 'Authentication cancelled' : result.error.message);
      const info = await loginAuth.getTokenInfo();
      if (!info.ok) return failText(info.error.message);
      if (!info.value.refreshTokenCached) return failText(SESSION_CANNOT_RENEW_MESSAGE, SESSION_CANNOT_RENEW_CODE);
      const summary = buildLoginSummary({
        elevatedAvailable: info.value.elevated.available,
        chatsvcaggAvailable: info.value.chatsvcagg.available,
        ic3Available: info.value.ic3.available,
        ...(info.value.session === undefined ? {} : { session: info.value.session }),
      });
      return okText(renderToString(fillNamesIn(summary, names), 'text'));
    }
  );

  server.registerTool(
    'status',
    {
      title: 'Show the cached tokens',
      description:
        'Show the four cached tokens (basic, elevated, chatsvcagg and ic3) and the SharePoint token of each host. For each token, it shows if the token is available and the seconds before its expiry. It also shows the scopes, the refresh method, and the data that the token lets you read. It reads only the token cache, and it does not make a Graph call or open a browser. Call it before login. If the token that a command uses is available, a sign-in is not necessary.',
      inputSchema: toolInput({}),
      annotations: { readOnlyHint: true, idempotentHint: true },
    },
    async (): Promise<CallToolResult> => {
      const result = await status.execute(auth);
      if (!result.ok) return failText(result.error.message, result.error.code, 'cli');
      return okText(renderToString(fillNamesIn(result.value, names), 'text'));
    }
  );
};

export { addAuthTools };
export type { AuthToolsDeps };
