import type { TokenInfo, TokenTierInfo } from '../ports/token-report.ts';
import { sessionHasEnded } from './session-report.ts';
import { TIER_CAPABILITY } from './token-tier-capability.ts';

// The `sharepoint` block of `status`: one block per cached host, keyed by host
// and sorted by host. The hosts are the user's own (owner's decision D6, option
// 2); `status` prints them, and no log event carries them.

type SharePointHostStatus = Omit<TokenTierInfo, 'refresh'>;

type SharePointStatus = {
  readonly reads: string;
  readonly refresh: TokenTierInfo['refresh'];
  // Present when the cache holds at least one host.
  readonly hosts?: Readonly<Record<string, SharePointHostStatus>>;
  // Present only when no host is cached.
  readonly reason?: string;
};

type Route = 'automatic' | 'no_refresh_token' | 'session_ended';

const NO_HOST_REASON: Readonly<Record<Route, string>> = {
  automatic: 'no SharePoint token yet. The first read of a recording fetches one for the host of that recording, from the shared refresh token.',
  no_refresh_token: 'no SharePoint token yet, and the token cache holds no refresh token, so none can be fetched. Run `{auth-bin} login`.',
  session_ended: 'no SharePoint token yet, and the sign-in session ended (about 24 hours after the browser sign-in), so none can be fetched. Run `{auth-bin} login`.',
};

const EXPIRED_REASON: Readonly<Record<Route, string>> = {
  automatic: 'expired, or expires in 5 minutes or less. The next read of a recording on this host fetches a new one from the shared refresh token.',
  no_refresh_token: 'expired, or expires in 5 minutes or less. The token cache holds no refresh token, so this token cannot renew itself. Run `{auth-bin} login`.',
  session_ended:
    'expired, or expires in 5 minutes or less. The sign-in session ended (about 24 hours after the browser sign-in), so this token cannot renew itself. Run `{auth-bin} login`.',
};

const routeOf = (info: TokenInfo): Route => {
  if (!info.refreshTokenCached) return 'no_refresh_token';
  return sessionHasEnded(info.session) ? 'session_ended' : 'automatic';
};

const hostStatus = (tier: TokenTierInfo, route: Route): SharePointHostStatus => {
  const block = { available: tier.available, expiresInSeconds: tier.expiresInSeconds, scopes: tier.scopes };
  return tier.available ? block : { ...block, reason: EXPIRED_REASON[route] };
};

const sharePointStatus = (info: TokenInfo): SharePointStatus => {
  const route = routeOf(info);
  const base = { reads: TIER_CAPABILITY['sharepoint'] ?? '', refresh: route === 'automatic' ? ('automatic' as const) : ('interactive' as const) };
  if (info.sharepoint === undefined) return { ...base, reason: NO_HOST_REASON[route] };
  const hosts = Object.entries(info.sharepoint).toSorted(([a], [b]) => (a < b ? -1 : 1));
  return { ...base, hosts: Object.fromEntries(hosts.map(([host, tier]) => [host, hostStatus(tier, route)])) };
};

export { sharePointStatus };
export type { SharePointStatus };
