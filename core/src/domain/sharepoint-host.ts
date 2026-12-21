import type { Result } from './result.ts';
import { err, ok } from './result.ts';

export type SharePointHost = string & { readonly __brand: 'SharePointHost' };

export type SharePointHostError = { readonly type: 'invalid_sharepoint_host' };

/**
 * The host of a SharePoint Online site or OneDrive: `contoso.sharepoint.com`,
 * `contoso-my.sharepoint.com`. It becomes the scope of a refresh-token
 * redemption (`https://<host>/.default`) and the destination of a SharePoint
 * bearer, so it is a trust boundary (hard rule 12): one name, then
 * `.sharepoint.com`, and nothing else (no port, no path, no user part, no
 * trailing dot). Any other value could aim a token at another host.
 *
 * The host is given back in lower case, because it is also the key of the
 * cached token, and DNS names do not depend on case. The error never quotes
 * the value it refused.
 */
const HOST_PATTERN = /^[a-z0-9][a-z0-9-]*\.sharepoint\.com$/;

export const parseSharePointHost = (raw: string): Result<SharePointHost, SharePointHostError> => {
  const host = raw.toLowerCase();
  if (!HOST_PATTERN.test(host)) return err({ type: 'invalid_sharepoint_host' });
  return ok(host as SharePointHost);
};

export const sharePointHostUnsafe = (raw: string): SharePointHost => raw as SharePointHost;
