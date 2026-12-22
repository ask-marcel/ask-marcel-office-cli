import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { TeamsRegion } from '@ask-marcel/office-core/domain/teams-region.ts';
import { teamsRegion } from '@ask-marcel/office-core/domain/teams-region.ts';
import { tokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import type { TokenIssuer, TokenRequest } from '../use-cases/ports/token-issuer.ts';
import type { SharePointTokenSource } from '@ask-marcel/office-core/use-cases/ports/sharepoint-token-source.ts';
import type { TokenError, TokenSource } from '@ask-marcel/office-core/use-cases/ports/token-source.ts';
import type { AuthManager } from './auth.ts';

// A library caller's own manager may have no issuer: the ladder's issuer is the
// only way to a SharePoint token, so there is none without it.
const NO_ISSUER_MESSAGE = 'This auth manager has no token issuer, so it cannot hand out a SharePoint token. Use the ladder of @ask-marcel/office-auth.';

// The cached region is pasted into every substrate URL; one that is not a region
// name stops the request rather than steering it to another path.
const INVALID_REGION_MESSAGE =
  'The token cache names a Teams region that is not a region name, so no chat request was sent. Run `{auth-bin} login --force` to capture the region again.';

// The in-process token source. Each call is the AuthManager call the Graph
// client made before the port existed, with the same arguments, so the ladder
// behaves as it did. The elevated getter gets no `awaitSignIn`: a background
// command fails fast rather than parking on a sign-in form.
//
// A refused basic or guest token is replaced through the ladder's issuer, as the
// `token` helper's `--reject` is: a newer cached token or a refresh, never the
// browser that `getAccessToken({ force })` opens. A manager with no issuer (a
// library caller's own) is asked by its own getter again; the Graph client sends
// the request again only if the getter gives a different token, and only once.
export const createAuthManagerTokenSource = (auth: AuthManager & Partial<Pick<TokenIssuer, 'issueToken'>>): TokenSource & SharePointTokenSource => {
  const past = async (request: TokenRequest, rejected: AccessToken | undefined, plain: () => Promise<Result<AccessToken, TokenError>>): Promise<Result<AccessToken, TokenError>> =>
    rejected === undefined || auth.issueToken === undefined ? plain() : auth.issueToken(request, await tokenFingerprint(rejected));
  return {
    graphToken: (tier, options) => (tier === 'elevated' ? auth.getElevatedAccessToken() : past({ tier }, options?.rejected, () => auth.getAccessToken())),
    guestToken: (tenant, options) => past({ tier: 'guest', tenant }, options?.rejected, () => auth.getGuestAccessToken(tenant)),
    // A rejected substrate token is a dead one, so the ladder redeems past its cache.
    substrateToken: (tier, options) => {
      const ask = options?.rejected === undefined ? undefined : { ignoreCache: true };
      return tier === 'ic3' ? auth.getIc3AccessToken(ask) : auth.getChatsvcaggAccessToken(ask);
    },
    // A SharePoint token comes only from the ladder's issuer, for one host; a
    // refused one is replayed past its fingerprint, as `--reject` is.
    sharePointToken: async (host, options) => {
      if (auth.issueToken === undefined) return err({ type: 'auth_failed', message: NO_ISSUER_MESSAGE, code: 'secondary_token_unavailable' });
      return auth.issueToken({ tier: 'sharepoint', host }, options?.rejected === undefined ? undefined : await tokenFingerprint(options.rejected));
    },
    substrateRegion: async (): Promise<Result<TeamsRegion, TokenError>> => {
      const region = teamsRegion(await auth.getChatsvcaggRegion());
      return region.ok ? region : err({ type: 'auth_failed', message: INVALID_REGION_MESSAGE, code: region.error.type });
    },
  };
};
