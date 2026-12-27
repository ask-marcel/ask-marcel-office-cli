import { z } from 'zod';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ReadCommand, ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { withDefaultSelect } from '@ask-marcel/office-core/use-cases/commands/build-command.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { appendOData, odataStringLiteral, selectExpandOptions, selectExpandSchema } from '@ask-marcel/office-core/use-cases/commands/odata-query.ts';
import { kqlSearchClause } from './search-escape.ts';

const schema = z.object({ userId: z.string().min(1) }).extend(selectExpandSchema.shape);

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
// An Azure AD object id or a UPN/email is a valid `/users/{id}` path segment;
// a bare display name is not, so it routes to the People API search instead.
const isIdentifier = (value: string): boolean => GUID.test(value) || value.includes('@');

// The name search surfaces external contacts whose `id` is a People-API blob
// (`uBT42cGHMke_08PinHqwRg==`), not a directory GUID. No Graph endpoint can
// resolve a person BY that id, so feeding it back would silently name-search
// the blob into `matches: []`. Detect the shape (one long base64-alphabet
// token, mixed case plus a digit — display names have spaces, diacritics, or
// are far shorter) and fail with the remedy instead.
const OPAQUE_CONTACT_ID = /^[A-Za-z0-9+/_-]{22,}={0,2}$/;
const looksLikeOpaqueContactId = (value: string): boolean => OPAQUE_CONTACT_ID.test(value) && /\d/.test(value) && /[A-Z]/.test(value) && /[a-z]/.test(value);

// Graph's default /users projection omits `department` (and carries
// `preferredLanguage` noise); this explicit projection is the "FULL profile"
// the help text promises. A user-supplied `--select` always wins.
const DEFAULT_SELECT = 'id,displayName,userPrincipalName,mail,jobTitle,department,officeLocation,businessPhones,mobilePhone';

const str = (value: unknown): string | undefined => (typeof value === 'string' ? value : undefined);

type PersonHit = {
  readonly id?: unknown;
  readonly displayName?: unknown;
  readonly jobTitle?: unknown;
  readonly department?: unknown;
  readonly scoredEmailAddresses?: ReadonlyArray<{ readonly address?: unknown }>;
};

const toCandidate = (p: PersonHit): Record<string, string | undefined> => ({
  id: str(p.id),
  displayName: str(p.displayName),
  mail: Array.isArray(p.scoredEmailAddresses) ? str(p.scoredEmailAddresses[0]?.address) : undefined,
  jobTitle: str(p.jobTitle),
  department: str(p.department),
});

const is404 = (error: GraphError): boolean => error.type === 'api_error' && error.status === 404;

// A /users read resolves on the BASIC token: `User.ReadBasic.All` plus the tenant's default
// member-read reaches jobTitle / department / office / phones / manager (probed live 2026-08-14).
// This is the common path and needs no browser login. Fall back to the elevated M365 token ONLY
// on a 403 — a tenant that restricts basic directory reads. The trigger is the 403, never a
// requested field: `department` rides in the default $select, so keying the fallback on a field
// would send every lookup to the elevated token, whose interactive-only re-capture is the very
// prompt the basic path exists to avoid.
const getProfile = async (graph: ReadGraph, path: string): ReturnType<ReadGraph['get']> => {
  const basic = await graph.get(path);
  if (basic.ok) return basic;
  if (basic.error.type === 'api_error' && basic.error.status === 403) return graph.getElevated(path);
  return basic;
};

const UNREADABLE_SEARCH: GraphError = {
  type: 'validation_error',
  code: 'user_search_unreadable',
  message: 'The search for the mail address came back in an unreadable shape, so it is not known if the person is there. Run the command again.',
};

// id / UPN / email → the FULL directory profile (basic token, elevated fallback via getProfile).
// encodeURIComponent is load-bearing: a guest UPN is `alice_x.com#EXT#@tenant...` and a raw `#` is
// the URL fragment delimiter — fetch would drop everything from it and hit the wrong user. Encoding
// (`#`→`%23`, `@`→`%40`) preserves the whole id; GUIDs pass through unchanged.
const resolveByIdentifier = async (graph: ReadGraph, userId: string, query: Parameters<typeof appendOData>[1]): ReturnType<ReadCommand['execute']> => {
  const direct = await getProfile(graph, appendOData(`/users/${encodeURIComponent(userId)}`, query));
  if (direct.ok || !userId.includes('@') || !is404(direct.error)) return direct;
  // The `@` input 404'd — it may be a `mail` that differs from the UPN. A guest carries
  // `alias@homeorg` as mail but `alias_homeorg#EXT#@tenant` as UPN, and /users/{key} resolves by
  // id/UPN only, never the mail attribute. Fall back to a mail-eq filter so a plain email resolves
  // too. odataStringLiteral escapes the quote and percent-encodes: a plus-addressed
  // `alice+news@contoso.com` would otherwise reach Graph as `alice news@…` and match nobody.
  const byMail = await getProfile(graph, appendOData(`/users?$filter=mail eq '${odataStringLiteral(userId)}'`, query));
  // A search that failed says nothing about the person: a "not found" here would be read as "no longer there".
  if (!byMail.ok) return byMail;
  const matches = (byMail.value as { readonly value?: ReadonlyArray<unknown> }).value;
  if (!Array.isArray(matches)) return err(UNREADABLE_SEARCH);
  return matches.length > 0 ? ok(matches[0]) : direct;
};

const execute: ReadCommand['execute'] = async (graph, params) => {
  const parsed = schema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  const { userId } = parsed.data;

  // id / UPN / email → full profile on the elevated token, with a mail-eq fallback when an email
  // is the user's `mail` but not their UPN (guests, aliases). See resolveByIdentifier.
  if (isIdentifier(userId)) return resolveByIdentifier(graph, userId, withDefaultSelect(parsed.data, DEFAULT_SELECT));

  if (looksLikeOpaqueContactId(userId)) {
    return err({
      type: 'validation_error',
      message: `--user-id '${userId}' looks like a People-API contact id — the id shape the name search returns for EXTERNAL contacts. Graph cannot resolve a person by that id (/users/{id} takes only directory GUIDs, UPNs, or emails). Re-run \`{read-bin} get-user --user-id\` with the candidate's mail instead.`,
    });
  }

  // A bare name → search the signed-in user's relevant-people graph (People API, basic
  // token, so it works even when the elevated token is cold). Returns candidates with
  // AAD ids so the caller disambiguates and re-queries by id for the full profile.
  // Embedded quotes are stripped (the People API has no phrase syntax); the clause
  // builder percent-encodes so names with `&` survive the wire.
  const result = await graph.get(`/me/people?${kqlSearchClause(userId.replaceAll('"', ''))}`);
  if (!result.ok) return result;
  const value = (result.value as { readonly value?: ReadonlyArray<PersonHit> }).value;
  return ok({ query: userId, matches: (Array.isArray(value) ? value : []).map(toCandidate) });
};

const meta: ReadCommandMeta = {
  summary:
    "Look up a directory user. Pass an Azure AD id, UPN, or email as --user-id and get that user's FULL profile (displayName, mail, jobTitle, department, officeLocation, phones) via GET /users/{id} on the basic token — no elevated login needed. On a tenant that restricts basic directory reads the id path falls back to the elevated M365 token; re-capture that with `{auth-bin} login` (preflight tiers with `{auth-bin} status`, no Graph call). An email resolves even when it is the user's `mail` rather than their sign-in UPN: guest / B2B users carry a `#EXT#` UPN whose local part is NOT their email address, so when the direct lookup 404s the command falls back to `GET /users?$filter=mail eq '<email>'` and returns the single match. Only THIS tenant's directory is queried: a person's home-tenant object id (e.g. a cross-tenant Teams `8:orgid:<home-id>` participant, whose id lives in their own tenant) and any email that is not their `mail`/UPN here are unresolvable by design — reach an external person via their LOCAL guest projection (by name, or by their real `mail`), never by their home id. Pass a NAME instead and it searches your relevant-people graph (GET /me/people) and returns candidate matches (id, displayName, mail, jobTitle, department) so you can pick the right person and re-query. Re-query by the candidate's `id` when it is a directory GUID; an EXTERNAL contact's candidate carries a base64-ish People-API id instead, which nothing can resolve — re-query those by the candidate's `mail` (the CLI rejects an opaque contact id with that remedy rather than returning empty matches). Name search covers colleagues in your people graph, not the whole tenant directory; use `microsoft-search-query` for a broader tenant-wide person search. Without `--select`, the profile ships a default projection of id, displayName, userPrincipalName, mail, jobTitle, department, officeLocation, businessPhones, mobilePhone.",
  category: 'user',
  graphMethod: 'GET',
  graphPathTemplate: '/users/{user-id}  (id / UPN; an email that misses falls back to /users?$filter=mail eq)  OR /me/people?$search="{user-id}"  (a bare name)',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/user-get',
  options: [
    {
      name: 'user-id',
      key: 'userId',
      required: true,
      description:
        'Azure AD user ID, UPN, or email (returns the full profile via the basic token, falling back to the elevated token only on tenants that restrict basic directory reads), OR a display name (returns relevant-people candidates on the basic token). Discover ids via `list-relevant-people` or `microsoft-search-query`.',
    },
    ...selectExpandOptions,
  ],
  example: "{read-bin} get-user --user-id 'alice@contoso.com' --select 'id,displayName,mail,jobTitle,department'",
  responseShape:
    'For an id / UPN / email: a single Microsoft Graph `user` resource projected to the default `$select` (id, displayName, userPrincipalName, mail, jobTitle, department, officeLocation, businessPhones, mobilePhone) unless `--select` overrides it; honours `--expand`. An email is tried against the sign-in UPN first, then falls back to the `mail` attribute (`$filter=mail eq`) so guest/B2B users resolve; an email that matches nobody returns the direct-path 404. That 404 comes only when both lookups answered: when the second one fails, its own error is the answer (a busy Graph, for example), so the person can still be there. For a name: `{ query, matches: [{ id, displayName, mail, jobTitle, department }] }` from the People API (empty `matches` when nobody in your relevant-people graph matches; re-query by a chosen GUID `id`, or by `mail` when the candidate is an external contact with a base64-ish People-API id — passing that id back is rejected with the same remedy). The id path resolves on the basic token; on a tenant that restricts basic directory reads it falls back to the elevated M365 token, which fail-fasts with `secondary_token_unavailable` when that token is cold (preflight with `{auth-bin} status`, re-capture with `{auth-bin} login`).',
  needsElevatedToken: true,
  effect: 'read',
  scopesRequired: ['User.Read.All'],
};

export { execute, meta, schema };
