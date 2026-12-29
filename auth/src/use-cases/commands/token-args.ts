import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { parseSharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tenantId } from '@ask-marcel/office-core/domain/tenant-id.ts';
import type { TokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import { parseTokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import type { RenewalFailure } from '../ports/auth-session.ts';
import type { TokenRequest, TokenTier } from '../ports/token-issuer.ts';

// The one line the helper prints when it hands out no token. `tier` is null when
// the caller named none the helper knows.
// `cause` is there only when the ladder knows why: `session_ended` when Entra
// refused the refresh token because the sign-in session ended. `reason` and `aadsts`
// are there only when a renewal was tried and failed.
type TokenFailureLine = {
  readonly errorCode: string;
  readonly tier: TokenTier | null;
  readonly message: string;
  readonly remedy: string;
  readonly cause?: 'session_ended';
} & Partial<RenewalFailure>;

type TokenArgs = { readonly request: TokenRequest; readonly rejected?: TokenFingerprint };

type Flag = '--tier' | '--tenant' | '--host' | '--reject';

const TIERS: ReadonlyArray<TokenTier> = ['basic', 'elevated', 'chatsvcagg', 'ic3', 'guest', 'sharepoint'];
const FLAGS: ReadonlyArray<Flag> = ['--tier', '--tenant', '--host', '--reject'];

// No message echoes what the caller passed: a bearer pasted where a fingerprint
// belongs would otherwise land on stdout in a failure line.
const FLAGS_MESSAGE = 'The token helper takes --tier, --tenant, --host and --reject, each at most once and each followed by its value.';
const TIER_MESSAGE = `--tier must be one of: ${TIERS.join(', ')}.`;
const REJECT_MESSAGE = '--reject must be the fingerprint of the refused token: its SHA-256 as 64 lowercase hex digits.';
const USAGE_REMEDY =
  'Call it as `{auth-bin} token --tier <basic|elevated|chatsvcagg|ic3|guest|sharepoint> [--tenant <guid>] [--host <host>] [--reject <fingerprint>]`; --tenant goes with the guest tier only, --host with the sharepoint tier only.';

const invalid = (message: string, tier: TokenTier | null): Result<never, TokenFailureLine> => err({ errorCode: 'invalid_arguments', tier, message, remedy: USAGE_REMEDY });

const isFlag = (name: string | undefined): name is Flag => FLAGS.some((flag) => flag === name);

// `--flag value` pairs and nothing else.
const readFlags = (argv: ReadonlyArray<string>): Partial<Record<Flag, string>> | undefined => {
  const flags: Partial<Record<Flag, string>> = {};
  for (let at = 0; at < argv.length; at += 2) {
    const name = argv[at];
    const value = argv[at + 1];
    if (!isFlag(name) || Object.hasOwn(flags, name) || value === undefined) return undefined;
    flags[name] = value;
  }
  return flags;
};

const guestRequest = (tenant: string | undefined): Result<TokenRequest, string> => {
  if (tenant === undefined) return err('The guest tier needs --tenant <guid>, the partner tenant that issues the token.');
  const id = tenantId(tenant);
  return id.ok ? ok({ tier: 'guest', tenant: id.value }) : err('--tenant must be a tenant GUID (8-4-4-4-12 hex digits).');
};

const sharePointRequest = (host: string | undefined): Result<TokenRequest, string> => {
  if (host === undefined) return err('The sharepoint tier needs --host <host>, the SharePoint host of the file (for example contoso-my.sharepoint.com).');
  const parsed = parseSharePointHost(host);
  return parsed.ok ? ok({ tier: 'sharepoint', host: parsed.value }) : err('--host must be a SharePoint host: one name, then .sharepoint.com, with no port and no path.');
};

// A guest token comes from a partner tenant's authority, and a SharePoint token
// is good for one host: each of the two tiers, and only that tier, names its own.
const requestFor = (tier: TokenTier, flags: Partial<Record<Flag, string>>): Result<TokenRequest, string> => {
  const tenant = flags['--tenant'];
  const host = flags['--host'];
  if (tier !== 'guest' && tenant !== undefined) return err('--tenant goes with the guest tier only.');
  if (tier !== 'sharepoint' && host !== undefined) return err('--host goes with the sharepoint tier only.');
  if (tier === 'guest') return guestRequest(tenant);
  if (tier === 'sharepoint') return sharePointRequest(host);
  return ok({ tier });
};

const parseTokenArgs = (argv: ReadonlyArray<string>): Result<TokenArgs, TokenFailureLine> => {
  const flags = readFlags(argv);
  if (flags === undefined) return invalid(FLAGS_MESSAGE, null);
  const tier = TIERS.find((known) => known === flags['--tier']);
  if (tier === undefined) return invalid(TIER_MESSAGE, null);
  const request = requestFor(tier, flags);
  if (!request.ok) return invalid(request.error, tier);
  const raw = flags['--reject'];
  if (raw === undefined) return ok({ request: request.value });
  const rejected = parseTokenFingerprint(raw);
  return rejected.ok ? ok({ request: request.value, rejected: rejected.value }) : invalid(REJECT_MESSAGE, tier);
};

export { parseTokenArgs };
export type { TokenArgs, TokenFailureLine };
