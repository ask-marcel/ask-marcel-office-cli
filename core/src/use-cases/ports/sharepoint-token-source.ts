import type { AccessToken } from '../../domain/access-token.ts';
import type { Result } from '../../domain/result.ts';
import type { SharePointHost } from '../../domain/sharepoint-host.ts';
import type { TokenAsk, TokenError } from './token-source.ts';

// Where a SharePoint bearer comes from: one token per host, from the
// environment or the token helper. A port of its own, beside TokenSource, so
// the sources and fakes built for the other tiers do not change.
export type SharePointTokenSource = {
  readonly sharePointToken: (host: SharePointHost, options?: TokenAsk) => Promise<Result<AccessToken, TokenError>>;
};
