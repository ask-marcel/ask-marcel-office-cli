import type { AccessToken } from '../domain/access-token.ts';
import { accessTokenUnsafe, isJwt } from '../domain/access-token.ts';
import { envVar } from '../domain/env-var.ts';
import { decodeJwtPayload, isTokenFresh } from '../domain/jwt-utils.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { SharePointHost } from '../domain/sharepoint-host.ts';
import type { SharePointTokenSource } from '../use-cases/ports/sharepoint-token-source.ts';
import type { TokenError } from '../use-cases/ports/token-source.ts';
import { TOKEN_VARIABLE } from './env-token-source.ts';

/*
 * A SharePoint token that a caller puts in ASKMARCEL_TOKEN_SHAREPOINT, in front
 * of the token helper, as the other tiers' variables are (env-token-source.ts).
 * When the variable is set, every SharePoint request takes its token from there
 * and only from there: a refused one is an error, never a silent switch to the
 * helper's identity. The token must be a JWT that has not expired, and a token
 * whose audience names another SharePoint host is refused. Any other audience
 * (the SharePoint app id, alone or at a tenant) names no host, so SharePoint
 * itself judges it. No message quotes a value or a host.
 */

type Env = Readonly<Record<string, string | undefined>>;

const VARIABLE = TOKEN_VARIABLE.sharepoint;
const ENV_TOKEN_INVALID = 'env_token_invalid';
const UNSET_OR_FIX = 'Put a fresh token in it, or unset it so the token helper is asked.';

// The host an audience names: the URL of a host, or the SharePoint app id with
// a host, at a tenant. Entra writes an audience in one of these forms or with
// no host; the pattern does not judge any other form.
const NAMED_HOST = /(?:https:\/\/|00000003-0000-0ff1-ce00-000000000000\/)([a-z0-9-]+\.sharepoint\.com)/i;

const invalid = (message: string): Result<never, TokenError> => err({ type: 'auth_failed', message, code: ENV_TOKEN_INVALID });

const unusable = (reason: string): Result<never, TokenError> => invalid(`${VARIABLE} does not hold a usable SharePoint token: ${reason}. ${UNSET_OR_FIX}`);

const namesAnotherHost = (raw: string, host: SharePointHost): boolean => {
  const aud = decodeJwtPayload(raw)['aud'];
  const named = typeof aud === 'string' ? NAMED_HOST.exec(aud)?.[1]?.toLowerCase() : undefined;
  return named !== undefined && named !== host;
};

const checked = (raw: string, host: SharePointHost): Result<AccessToken, TokenError> => {
  if (!isJwt(raw)) return unusable('it is not a JWT');
  if (!isTokenFresh(raw)) return unusable('it has expired, or expires within five minutes');
  if (namesAnotherHost(raw, host)) return unusable('it is a token for another SharePoint host than the one asked for');
  return ok(accessTokenUnsafe(raw));
};

const refused = (): Result<never, TokenError> =>
  invalid(`SharePoint refused the token in ${VARIABLE} (HTTP 401). A token from the environment is never replaced by another one. ${UNSET_OR_FIX}`);

export const createEnvSharePointTokenSource = (env: Env, helper: SharePointTokenSource): SharePointTokenSource => ({
  sharePointToken: async (host, options) => {
    const raw = envVar(VARIABLE, env[VARIABLE]);
    if (!raw.ok) return helper.sharePointToken(host, options);
    return options?.rejected === undefined ? checked(raw.value, host) : refused();
  },
});
