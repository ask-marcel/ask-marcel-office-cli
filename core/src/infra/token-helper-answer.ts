import type { AccessToken } from '../domain/access-token.ts';
import { accessTokenUnsafe, isJwtShaped } from '../domain/access-token.ts';
import { parseJson } from '../domain/json.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { ProcessRunResult } from '../use-cases/ports/process-runner.ts';
import type { TokenError, TokenTier } from '../use-cases/ports/token-source.ts';
import { INSTALLED_PACKAGE } from '../domain/installed-package.ts';

/*
 * Reads the token helper's one line (docs/plans/2026-10-01-package-split.md,
 * Token protocol): `{ accessToken, expiresOn, region? }` with exit 0, or
 * `{ errorCode, tier, message, remedy, cause?, reason?, aadsts? }` with exit 1 or
 * 2. A failure is told with the exit code, the stdout length, the errorCode, cause
 * and reason that this caller knows, and a plain AADSTS code. Nothing else the
 * helper printed is told: its stdout reaches no error, log or MCP result, so a
 * token printed where it should not be goes nowhere.
 */

// `region` comes with the two chat tiers, unchecked: it is checked where a URL
// takes it.
export type HelperToken = { readonly token: AccessToken; readonly expiresOn: number; readonly region?: string };

const KNOWN_CODES: ReadonlyArray<string> = [
  'not_authenticated',
  'secondary_token_unavailable',
  'auth_cancelled',
  'sign_in_in_progress',
  'token_cache_unwritable',
  'invalid_arguments',
];

// The causes that the helper can add to a failure line. `session_ended`: Entra
// refused the refresh token because the sign-in session ended (about 24 hours
// after the browser sign-in). A cause not in this list goes nowhere.
const KNOWN_CAUSES: ReadonlyArray<string> = ['session_ended'];

// Why a renewal gave no token: Entra refused it, or no usable answer came. The
// code of Entra is named only when it is a plain AADSTS code.
const KNOWN_REASONS: ReadonlyArray<string> = ['refused', 'no_answer'];
const AADSTS_CODE = /^AADSTS\d{1,10}$/;

// The helper's own rule: a failure that carries no code gets its tier's.
export const tierCode = (tier: TokenTier): string => (tier === 'basic' ? 'not_authenticated' : 'secondary_token_unavailable');

const fieldOf = (parsed: unknown, name: string): unknown =>
  typeof parsed === 'object' && parsed !== null && !Array.isArray(parsed) ? (parsed as Record<string, unknown>)[name] : undefined;

const knownCode = (parsed: unknown): string | undefined => {
  const code = fieldOf(parsed, 'errorCode');
  return KNOWN_CODES.find((known) => known === code);
};

const knownCause = (parsed: unknown): string | undefined => {
  const cause = fieldOf(parsed, 'cause');
  return KNOWN_CAUSES.find((known) => known === cause);
};

const knownReason = (parsed: unknown): string | undefined => {
  const reason = fieldOf(parsed, 'reason');
  return KNOWN_REASONS.find((known) => known === reason);
};

const plainAadsts = (parsed: unknown): string | undefined => {
  const aadsts = fieldOf(parsed, 'aadsts');
  return typeof aadsts === 'string' && AADSTS_CODE.test(aadsts) ? aadsts : undefined;
};

const BY_HAND_FLAG: Partial<Readonly<Record<TokenTier, string>>> = { guest: ' --tenant <guid>', sharepoint: ' --host <host>' };

const byHand = (tier: TokenTier): string => `{auth-bin} token --tier ${tier}${BY_HAND_FLAG[tier] ?? ''}`;

// The sharepoint tier is newer than the other five: an auth package older than
// this one refuses it as an argument it does not know.
const OLDER_HELPER = ` An auth program older than this one does not know this tier: update ${INSTALLED_PACKAGE}.`;

const olderHelper = (tier: TokenTier, code: string | undefined): string => (tier === 'sharepoint' && code === 'invalid_arguments' ? OLDER_HELPER : '');

const failed = (tier: TokenTier, run: ProcessRunResult, parsed: unknown): Result<never, TokenError> => {
  const code = knownCode(parsed);
  const cause = knownCause(parsed);
  const reason = knownReason(parsed);
  const told = [
    code === undefined ? 'no errorCode it knows' : `errorCode ${code}`,
    cause === undefined ? undefined : `cause ${cause}`,
    reason === undefined ? undefined : `reason ${reason}`,
    plainAadsts(parsed),
  ]
    .filter((part) => part !== undefined)
    .join(', ');
  const bytes = new TextEncoder().encode(run.stdout).byteLength;
  return err({
    type: 'auth_failed',
    message: `The token helper gave no ${tier} token: exit code ${run.exitCode}, ${told}, ${bytes} bytes on stdout. Run it by hand (\`${byHand(tier)}\`) to read its message and remedy.${olderHelper(tier, code)}`,
    code: code ?? tierCode(tier),
  });
};

const tokenOf = (parsed: unknown): HelperToken | undefined => {
  const token = fieldOf(parsed, 'accessToken');
  const expiresOn = fieldOf(parsed, 'expiresOn');
  const region = fieldOf(parsed, 'region');
  if (typeof token !== 'string' || !token.startsWith('eyJ') || !isJwtShaped(token) || typeof expiresOn !== 'number') return undefined;
  return { token: accessTokenUnsafe(token), expiresOn, ...(typeof region === 'string' ? { region } : {}) };
};

export const readHelperAnswer = (tier: TokenTier, run: ProcessRunResult): Result<HelperToken, TokenError> => {
  const parsed = parseJson(run.stdout);
  const answer = parsed.ok ? parsed.value : undefined;
  const token = run.exitCode === 0 ? tokenOf(answer) : undefined;
  return token === undefined ? failed(tier, run, answer) : ok(token);
};
