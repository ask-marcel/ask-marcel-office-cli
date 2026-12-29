/**
 * Translate Graph / substrate / CLI / validation errors into actionable hints.
 *
 * bare `error: ErrorInvalidIdMalformed: Id is
 * malformed.` had no remedy for the LLM — it had to guess where the bad ID
 * came from. This module is the centralised "what should I do about this"
 * lookup: pattern-match the error code (or, as a fallback, a substring of
 * the message) and surface a one-line hint plus a `source` classifier so
 * the LLM can branch on whether the failure is server-side, substrate-side,
 * CLI-side, or a Zod validation rejection. Surfaced through the standard
 * error envelope in both `--output json` (as `hint` / `source` fields) and
 * `--output text` (as `hint:` / `source:` lines under the existing `error:`
 * line).
 *
 * the four error-envelope variants are
 * - `graph` — public Microsoft Graph API at /v1.0/
 * - `substrate` — Microsoft-internal chat substrates (chatsvcagg / IC3).
 * Tagged at the infra layer with `substrateHttp{N}_{name}`.
 * - `cli` — CLI itself (Commander parser, CLI rewrites of Graph
 * errors via `cli_rewrite_*` and `cli_reject_*` codes)
 * - `validation` — Zod schema validation from use-cases (no `code` — pure
 * message-pattern fallback)
 *
 * Rule precedence: specific code matchers run FIRST, then message-pattern
 * fallbacks. The generic-validation rule sits LAST so it never overrides a
 * code-based remedy.
 *
 * The table is intentionally small and biased toward HIGH-FREQUENCY errors
 * an LLM actually hits. Adding more entries is cheap; the lookup is O(n)
 * on a tiny n.
 */

export type ErrorSource = 'graph' | 'substrate' | 'cli' | 'validation';

export type ErrorHint = {
  readonly hint: string;
  readonly source: ErrorSource;
};

type HintRule = {
  readonly source: ErrorSource;
  readonly hint: string;
  readonly matchCode?: (code: string) => boolean;
  readonly matchMessage?: (message: string) => boolean;
};

// The message of a token helper failure that named this code
// (infra/token-helper-answer.ts).
const helperGaveNoToken = (message: string, code: string): boolean => message.startsWith('The token helper gave no ') && message.includes(`errorCode ${code},`);

const HINT_RULES: ReadonlyArray<HintRule> = [
  // ═══ CODE-BASED RULES (specific codes first; these always win over message-
  // pattern fallbacks below) ═══════════════════════════════════════════════
  // ─── CLI rejections (use-case validation with structured codes) ──────────
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_search_with_filter',
    hint: 'Use `{read-bin} list-mail-messages --filter ...` for OData filtering, or drop `--filter` here and rely on the KQL query string alone. Graph rejects `$search` + `$filter` together on /me/messages.',
  },
  // (resolver siblings): the two cross-rejection codes
  // emitted by resolve-mail-link and resolve-calendar-link when handed the
  // wrong link type. Both point at the correct sibling so the LLM gets the
  // remedy in `hint` instead of generic validation boilerplate.
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_calendar_link_on_mail_resolver',
    hint: 'Re-run with `{read-bin} resolve-calendar-link --url <same-url>` — the URL is an Outlook calendar item link, not a mail message link. The returned `eventId` feeds `get-calendar-event`; the mail equivalent is `messageId` from `resolve-mail-link`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_mail_link_on_calendar_resolver',
    hint: 'Re-run with `{read-bin} resolve-mail-link --url <same-url>` — the URL is an Outlook mail message link, not a calendar item link. The returned `messageId` feeds `get-mail-message` or `convert-mail-to-markdown`.',
  },
  // v1.4.0 re-audit Nit 1 — cross-resolver pointer completeness. Five
  // gaps in the mail/calendar/drive-share/teams pointer matrix close with
  // the four new `cli_reject_*` codes below, each pointing at the
  // correct sibling resolver in the same style as the existing
  // mail↔calendar pair.
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_teams_link_on_mail_resolver',
    hint: 'Re-run with `{read-bin} resolve-teams-link --url <same-url>` — the URL is a Teams `/l/message/...` link, not an Outlook mail message link. The returned `chatId` + `messageId` feed `get-teams-chat-message` or `list-teams-chat-history`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_mail_link_on_drive_share_resolver',
    hint: 'Re-run with `{read-bin} resolve-mail-link --url <same-url>` — the URL is an Outlook mail message link, not a OneDrive / SharePoint sharing URL. The returned `messageId` feeds `get-mail-message` or `convert-mail-to-markdown`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_calendar_link_on_drive_share_resolver',
    hint: 'Re-run with `{read-bin} resolve-calendar-link --url <same-url>` — the URL is an Outlook calendar item link, not a OneDrive / SharePoint sharing URL. The returned `eventId` feeds `get-calendar-event`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_teams_link_on_drive_share_resolver',
    hint: 'Re-run with `{read-bin} resolve-teams-link --url <same-url>` — the URL is a Teams `/l/message/...` link, not a OneDrive / SharePoint sharing URL. The returned `chatId` + `messageId` feed `get-teams-chat-message`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_drive_share_link_on_teams_resolver',
    hint: 'Re-run with `{read-bin} resolve-drive-share-link --url <same-url>` — the URL is a OneDrive / SharePoint share link (`*.sharepoint.com` or `1drv.ms`), not a Teams message link. The returned `graphPath` (`/shares/{token}/driveItem`) feeds `get-drive-item`, `download-drive-item-content`, or the conversion siblings.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_mail_link_on_teams_resolver',
    hint: 'Re-run with `{read-bin} resolve-mail-link --url <same-url>` — the URL is an Outlook mail message link, not a Teams message link. The returned `messageId` feeds `get-mail-message` or `convert-mail-to-markdown`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'cli_reject_calendar_link_on_teams_resolver',
    hint: 'Re-run with `{read-bin} resolve-calendar-link --url <same-url>` — the URL is an Outlook calendar item link, not a Teams message link. The returned `eventId` feeds `get-calendar-event`.',
  },
  {
    source: 'cli',
    matchCode: (c) => c.startsWith('cli_rewrite_'),
    hint: 'The CLI translated a Graph error into a clearer message before surfacing it. The actionable bit is in the message text itself (read past the headline).',
  },
  // ─── CLI: Commander.js parser errors ─────────────────────────────────────
  {
    source: 'cli',
    matchCode: (c) => c === 'commander.unknownOption',
    hint: 'Unknown CLI flag. Run `{bin} <command> --help` for the supported flags on that command, or `{bin} help-json --terse --category <name>` (~8 KB) to scan the whole category.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'commander.excessArguments',
    hint: 'Unexpected bare-word argument(s). This command takes only `--flags`, never positional words — a token like `item--id` or `id` is read as a stray positional. The usual cause is a mistyped flag: `item--id` should be `--item-id`, and every flag needs its leading `--`. Run `{bin} <command> --help` for the exact flag spellings.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'commander.missingMandatoryOptionValue' || c === 'commander.optionMissingArgument',
    hint: 'A required CLI flag is missing or was passed without its value. A common cause is a mistyped flag read as a bare word: `item--id x` is parsed as a positional, leaving the real `--item-id` unset — every flag needs its leading `--`. Run `{bin} <command> --help` for the full required-params list with their value shapes.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'commander.missingArgument',
    hint: 'A required positional argument is missing (typically `{bin} docs <command>` or `{bin} help <command>`). Run `{bin} <command> --help` for the argument shape.',
  },
  {
    source: 'cli',
    // `cli_unknown_command` is emitted by
    // the CLI's own `docs <unknown>` and `help <unknown>` paths so the
    // envelope shape matches Commander's `commander.unknownCommand`. Same
    // hint — both are the "this subcommand doesn't exist" surface.
    matchCode: (c) => c === 'commander.unknownCommand' || c === 'cli_unknown_command',
    hint: 'Unknown {bin} subcommand. Run `{bin} help-json --terse` (~41 KB across all categories) or `{bin} help-json --terse --category mail` (~8 KB for one category) to discover the right command.',
  },
  {
    source: 'cli',
    matchCode: (c) => c === 'commander.invalidArgument',
    hint: 'A CLI flag value failed type validation (e.g. `--top abc` when an integer was expected). Run `{bin} <command> --help` for the expected value shape per flag.',
  },
  // ─── Substrate: Microsoft-internal chat substrates (chatsvcagg / IC3) ────
  {
    source: 'substrate',
    matchCode: (c) => c.startsWith('substrateHttp'),
    hint: 'Microsoft-internal chat substrate (chatsvcagg / IC3) returned an HTTP error. This surface is **experimental** — it rides routes that are not in the public Graph API and can move without notice (they moved once already, in 2026-05). 4xx usually means a stale region, expired bearer (try `{auth-bin} login`), or a chat ID from the wrong substrate. 5xx is typically transient — retry once. The commands flagged `stability: experimental` in `help-json` all surface this code.',
  },
  // ─── Graph: ID malformed / item not found ────────────────────────────────
  // when the failing URL was against
  // `/mailFolders/`, the infra layer (`contextualizeCode` in graph-request.ts)
  // tags the code with `_mailFolders` so the hint can specifically recommend
  // well-known folder names. This rule must run BEFORE the generic
  // `InvalidIdMalformed` rule (rule order is "first match wins").
  {
    source: 'graph',
    matchCode: (c) => c === 'ErrorInvalidIdMalformed_mailFolders' || c === 'InvalidIdMalformed_mailFolders',
    hint: 'The `--mail-folder-id` value is malformed. Well-known folder names ALSO work — try `inbox`, `sentitems`, `drafts`, `outbox`, `deleteditems`, `archive`, `junkemail`. For a tenant-specific folder, source the ID via `{read-bin} list-mail-folders` or `{read-bin} list-mail-child-folders --mail-folder-id inbox`.',
  },
  {
    source: 'graph',
    matchCode: (c) => c === 'ErrorInvalidIdMalformed' || c === 'InvalidIdMalformed',
    hint: "The ID you passed isn't valid for this endpoint. Source IDs from a sibling `list-*` command (e.g. `list-mail-messages`, `list-folder-files`, `list-chats`) — never construct them by hand. For Teams chat IDs, `list-chats` or `find-chats-with-user`; for Outlook message IDs, `list-mail-messages` or `list-mail-folder-messages`.",
  },
  {
    source: 'graph',
    // Capital `ItemNotFound` (no Error prefix) is the shape /teams/, /groups/,
    // and /users/ emit; the other variants come from /mailFolders/, /events/,
    // and the SharePoint family. All share the same remedy.
    matchCode: (c) => c === 'ErrorItemNotFound' || c === 'itemNotFound' || c === 'ItemNotFound' || c === 'ResourceNotFound',
    hint: 'The ID is well-formed but the resource is missing — it may have been deleted, moved, or never existed in this tenant. Re-fetch via the relevant `list-*` command before retrying. An Outlook message id also changes when the message moves to another folder (an archive rule, a sweep), so a message listed a moment ago can answer this: find it again by its thread with `list-conversation-messages --conversation-id <its conversationId>`.',
  },
  // v1.4.0 audit #8: Graph emits `BadRequest: <fooId> needs to be a valid
  // GUID.` for every /teams/, /groups/, /users/ malformed-ID case. Pattern-
  // match on the "needs to be a valid GUID" substring so a single rule
  // covers the whole family.
  {
    source: 'graph',
    matchMessage: (m) => /needs to be a valid GUID/i.test(m),
    hint: 'The ID needs to be a 36-character GUID (e.g. `19a8c4f0-1234-5678-90ab-cdef01234567`), not a short alias or display name. Source it from a sibling `list-*` command: `list-joined-teams` for team IDs, `list-groups` for group IDs, `list-relevant-people` / `get-current-user` for user IDs. Pass the `id` field verbatim, never the `displayName`.',
  },
  // v1.4.0 re-audit Nit 2 — three malformed-ID surfaces that don't trip
  // the `needs to be a valid GUID` predicate but emit equally opaque
  // bare envelopes. One rule per family, each pointing at the matching
  // discovery command.
  //
  // 1. Groups directory: `Request_BadRequest` + "Invalid object identifier"
  // (`get-group --group-id 12345-not-real` etc.)
  {
    source: 'graph',
    matchMessage: (m) => /Invalid object identifier/i.test(m),
    hint: 'The directory object ID is malformed. For groups, source a valid one via `{read-bin} list-groups --select id,displayName`. For users, via `{read-bin} list-relevant-people --select id,userPrincipalName,displayName` or `{read-bin} get-current-user` (for the signed-in user). IDs are 36-character GUIDs (e.g. `19a8c4f0-1234-5678-90ab-cdef01234567`), not display names.',
  },
  // 2. Teams channels: `BadRequest: channelId is not valid.`
  // (`get-team-channel --channel-id x` etc.)
  {
    source: 'graph',
    matchMessage: (m) => /channelId is not valid|invalid channel id/i.test(m),
    hint: 'The Teams channel ID is not valid. Source it via `{read-bin} list-team-channels --team-id <team-id>` and pass the `id` field of the channel verbatim — Graph rejects display names and short aliases. The team ID itself comes from `{read-bin} list-joined-teams`.',
  },
  // 3. Planner / generic resource-not-found bare message: `The requested
  // item is not found.` Planner notably emits this with `code: ""` so
  // the existing `itemNotFound | ResourceNotFound` code-rule cannot
  // match — message-pattern fallback is the only path.
  {
    source: 'graph',
    matchMessage: (m) => /requested item is not found/i.test(m),
    hint: 'Resource missing — the ID may have been deleted, moved, or never existed in this tenant. For Planner: re-fetch via `list-planner-plans` (plans), `list-plan-buckets --planner-plan-id <id>` (buckets), or `list-planner-tasks` (tasks). For To-Do: `list-todo-task-lists` then `list-todo-tasks --todo-task-list-id <id>`. For Outlook mail / calendar / SharePoint: re-fetch via the relevant `list-*` command before retrying.',
  },
  // ─── Graph: scope missing (matched first so it wins over the generic ────
  // Forbidden / accessDenied rule below — Graph emits MissingScope as a
  // message substring inside an outer Forbidden envelope, so checking
  // by-message-first lets us prefer the more-specific hint).
  {
    source: 'graph',
    matchMessage: (m) => /Missing scope/i.test(m),
    hint: "The cached token doesn't include the required scope. Run `{auth-bin} status` to see what's granted; the Teams web-client appid has a fixed scope ceiling, so missing scopes can't be added without a different Azure registration.",
  },
  // ─── Graph: generic access denied / forbidden ────────────────────────────
  // user reported `ErrorAccessDenied` as a
  // bare-envelope case. Add it to the same rule — semantically identical.
  {
    source: 'graph',
    matchCode: (c) => c === 'accessDenied' || c === 'Forbidden' || c === 'AccessDenied' || c === 'ErrorAccessDenied',
    hint: 'The signed-in user doesn\'t have access to this resource. For shared mailboxes this usually means no delegated read access; for SharePoint files / lists it means no view permission; for Teams chats it can mean the chat substrate dropped the token tier — try `{auth-bin} login` to refresh. Also run `{auth-bin} status` to confirm the cached token actually includes the scope this endpoint needs. For a OneDrive or SharePoint sharing link (`{read-bin} resolve-drive-share-link`), the link can be only for specified persons, the owner can remove it, or it can expire. Open the link in a browser with the same account. If the browser shows "You need access", Graph is correct: ask the owner for access.',
  },
  // ─── Graph: unknown $select / $orderby field (RequestBroker--ParseUri) ───
  // pattern-matched on errorCode because the
  // RequestBroker-- prefix is Graph's structural OData parser signature —
  // every unknown-field rejection lands here regardless of message wording.
  {
    source: 'graph',
    matchCode: (c) => c === 'RequestBroker--ParseUri',
    hint: 'OData parser rejected the URL — usually because a field name passed to `--select` or `--orderby` (or referenced in `--filter`) does not exist on this resource type. Look up the valid field names in `{bin} docs <command>` (the `responseShape` section); Graph silently DROPS unknown fields from `--select` but REJECTS them from `--orderby` and `--filter`.',
  },
  // ─── Graph: ErrorInvalidUser (bad UPN / object ID on shared-mailbox & friends) ─
  // /users/{upn-or-id} family. The bad
  // identifier is usually a typo'd email or a guest-user upn that doesn't
  // exist in this tenant.
  {
    source: 'graph',
    matchCode: (c) => c === 'ErrorInvalidUser' || c === 'Request_ResourceNotFound',
    hint: "User principal name or object ID not found in this tenant. Source a real one via `{read-bin} list-relevant-people --select id,userPrincipalName,displayName`, `{read-bin} get-current-user` (for the signed-in user), or `{read-bin} list-groups --select id,displayName` (when you wanted a group, not a user). Guest UPNs use the `_` form: `alice_contoso.com#EXT#@yourtenant.onmicrosoft.com`, not `alice@contoso.com`. A cross-tenant / home identity has no path here: a foreign-tenant object ID (e.g. a Teams `8:orgid:<home-id>` participant, whose id lives in THEIR tenant) or an email that is not the user's `mail`/UPN in this tenant is unresolvable by design — your directory holds only its own members and the LOCAL guest projection of an external person, which you reach by name (`get-user --user-id '<name>'`) or by their real `mail`, never by their home id.",
  },
  // ─── Graph: ErrorInvalidParameter (Excel & calendar-view families) ───────
  // two rules — the specific calendar
  // date-inversion message wins first (pure message-pattern, no code-match
  // so it doesn't gate on the code label); the generic `ErrorInvalidParameter`
  // code rule catches the rest. `ruleMatches` is OR-semantic — keeping the
  // specific rule message-only avoids it firing the date-inversion hint on
  // every ErrorInvalidParameter case.
  {
    source: 'graph',
    matchMessage: (m) => /StartDateTime should be earlier|StartDateTime.*EndDateTime|EndDateTime.*Start/i.test(m),
    hint: 'Calendar window is inverted: `--start-date-time` must be earlier than (or equal to) `--end-date-time`. The CLI accepts relative shapes — for "the next 7 days" use `--start-date-time today --end-date-time +7d`; for "the last 7 days" use `--start-date-time 7d --end-date-time now`. Swap the values if you typed them in the wrong order.',
  },
  {
    source: 'graph',
    matchCode: (c) => c === 'ErrorInvalidParameter',
    hint: 'An input parameter to this endpoint is invalid. Re-read `{bin} <command> --help` for the exact value shapes (calendar windows want ISO-8601 or relative dates; Excel ranges want A1-style addresses; user/group references want GUIDs or UPNs). The Graph error message names the offending parameter — read past the `ErrorInvalidParameter:` prefix for the specifics.',
  },
  // ─── Graph: invalidArgument (Excel range malformed is the canonical case) ─
  // /workbook/range, /workbook/tables/...,
  // and a few /me/calendar paths emit `invalidArgument` for parameter shape
  // failures. The Excel-range case is the high-frequency one an LLM hits.
  {
    source: 'graph',
    matchCode: (c) => c === 'invalidArgument',
    hint: 'A request argument has the wrong shape. The most common case is an Excel `--address` that is not A1-style — valid forms are `A1`, `A1:C5`, `Sheet1!A1:C5`, or a defined-name from `{read-bin} list-excel-defined-names`. For other endpoints, the Graph message text names the offending parameter — read past the `invalidArgument:` prefix for the specifics.',
  },
  // ─── Graph: partner-tenant audience ──────────────────────────────────────
  // Placed ABOVE the token-expiry rule on purpose. Both are 401s and both look
  // like an auth problem, but re-authenticating cannot fix this one: no home
  // tier can read a foreign tenant's SharePoint. An agent told to `login` here
  // loops. Matches the code (what the CLI itself emits) OR the message (a
  // pasted error, where the code is gone).
  {
    source: 'graph',
    matchCode: (c) => c === 'invalidAudienceUri',
    matchMessage: (m) => /invalidAudienceUri/i.test(m),
    hint: 'The file lives in a PARTNER tenant you are only a guest in. Graph cannot mint a SharePoint token for a foreign tenant, so no home token reaches it and `login` will not help — re-authenticating just loops. Pass `--tenant-id <guid>` to sign the call with a guest token for the owning tenant; `resolve-drive-share-link` returns that GUID as `tenantId` for any sharing URL whose file lives elsewhere. If this was a paginated follow-up, the cursor carries no tenant at all: pass `next-page` the SAME `--tenant-id` the originating command used.',
  },
  // ─── Token helper: no session, or a secondary token that is gone ─────────
  // The helper's own message and remedy never reach an error
  // (token-helper-answer.ts), so the remedy is said here. A plain `login` is
  // the first step for every tier: it renews the session and captures the
  // elevated token again when that token is missing. A guest tenant or a bad
  // Teams region can need more, so the hint keeps the helper command as the
  // second step. Matched on the message, not on the code
  // alone: the auth bin gives the same codes with a message that already names
  // `login`, and a helper failure with no code it knows keeps the bare message.
  // The helper says why when it knows: Entra refused the refresh token because
  // the sign-in session ended. Placed above the two rules below, so the remedy
  // is given one time only.
  {
    source: 'cli',
    matchMessage: (m) => m.startsWith('The token helper gave no ') && m.includes(', cause session_ended,'),
    hint: 'The sign-in session ended: Microsoft limits it to about 24 hours after the browser sign-in, and a sign-in policy of your organization can make it shorter. A renewal does not move that limit. Run `{auth-bin} login` in a terminal (a plain login starts a new session), then retry. If it opens no browser, add `--renew`. `{auth-bin} status` shows the predicted end of the new session, and a policy can end it earlier.',
  },
  // No usable answer came for the renewal, so the sign-in is not in doubt.
  {
    source: 'cli',
    matchMessage: (m) => m.startsWith('The token helper gave no ') && m.includes(', reason no_answer,'),
    hint: 'Microsoft gave no usable answer when the token was renewed: the network or the service can be down. Try again first. If it still fails with a good network, run `{auth-bin} login` in a terminal, then retry. `{auth-bin} status` shows every token.',
  },
  {
    source: 'cli',
    matchMessage: (m) => helperGaveNoToken(m, 'not_authenticated'),
    hint: 'No Microsoft 365 session is available. Run `{auth-bin} login` in a terminal to sign in, then retry. `{auth-bin} status` shows every token.',
  },
  {
    source: 'cli',
    matchMessage: (m) => helperGaveNoToken(m, 'secondary_token_unavailable'),
    hint: 'The token this command needs is expired or was not captured at login. Run `{auth-bin} login` in a terminal on a machine with a browser, then retry: a command does not open a browser for this token. `{auth-bin} status` shows every token. If the token is still absent after the sign-in (a guest tenant, a Teams region), run the helper command named in the error to read the exact cause.',
  },
  // ─── Graph: auth token expired ───────────────────────────────────────────
  {
    source: 'graph',
    matchCode: (c) => c === 'InvalidAuthenticationToken' || c === 'TokenExpired',
    hint: 'The cached access token is invalid or expired. Run `{auth-bin} login` to re-authenticate, then retry. Use `{auth-bin} status` to inspect `expiresInSeconds` ahead of time on long-running sessions.',
  },
  // ─── Graph: throttling ───────────────────────────────────────────────────
  {
    source: 'graph',
    matchCode: (c) => c === 'TooManyRequests' || c === '429',
    hint: 'Throttled by Graph. Wait the `retryAfterSeconds` interval on this envelope (Graph’s `Retry-After`, in seconds) before retrying; for paginated walks, lower `--top` or add a delay between pages. Microsoft applies per-app and per-user limits separately.',
  },
  // ═══ MESSAGE-PATTERN FALLBACKS (run only when no code-based rule matched) ═
  // ─── Graph: $search KQL parse errors ─────────────────────────────────────
  {
    source: 'graph',
    matchMessage: (m) => /An identifier was expected at position 0|Syntax error: character .* is not valid at position/i.test(m),
    hint: 'KQL parse error — the `--query` expression is malformed KQL. Property queries look like `subject:invoice from:alice`; phrase search IS supported: `--query \'"multi word"\'` and embedded `subject:"multi word"` both work (the CLI escapes your quotes into KQL phrase quotes and percent-encodes the value on the wire). Check for unbalanced quotes or parentheses and stray operators (`AND`/`OR` must sit between terms).',
  },
  // ─── Graph: invalid $orderby column ──────────────────────────────────────
  // covers `Invalid orderby property 'foo' for resource 'message'`
  // and variants. The remedy is always "use a column that actually exists".
  {
    source: 'graph',
    matchMessage: (m) => /Invalid orderby property/i.test(m),
    hint: 'The `--orderby` column is not a valid sort key on this resource. Run `{bin} docs <command>` and use a column that appears in `responseShape`. Common gotchas: `subject` and `body` are not sortable on `message`; `displayName` is rarely sortable on `chat`. Stick to id/dateTime/numeric fields.',
  },
  // ─── Graph: $filter parse error / OData quoting ──────────────────────────
  // broadened the regex to catch the spaced
  // form `Invalid filter clause: Syntax error at position N` (the
  // RequestBroker emits this on bare `iswhatever 12` etc.) on top of the
  // older `The expression '...' is not valid` shape.
  {
    source: 'graph',
    matchMessage: (m) => /expression\s+'.+'\s+is not valid|invalid\s*filter\s*clause|filter expression must be|Syntax error at position/i.test(m),
    hint: "The `--filter` value is not valid OData. Quoting rules: string literals MUST use single quotes (`subject eq 'invoice'`), NOT double quotes. Embed a single quote by doubling it (`O''Brien`). Booleans/numbers/dates are unquoted (`isRead eq false`, `receivedDateTime ge 2026-01-01T00:00:00Z`). Wrap the whole flag value in shell DOUBLE quotes so the inner single quotes survive (`--filter \"subject eq 'invoice'\"`). Operator names are `eq ne gt ge lt le and or not contains startswith endswith` — there is no `iswhatever` / `isin` / `like`.",
  },
  // ─── Graph: calendarView date inversion ──────────────────────────────────
  {
    source: 'graph',
    matchMessage: (m) => /end date time must be greater than the start date time|endDateTime.*start|invalid.*time range/i.test(m),
    hint: 'Calendar window is inverted: `--end-date-time` must be strictly after `--start-date-time`. The CLI accepts relative shapes — for "the next 7 days" use `--start-date-time today --end-date-time +7d`; for "the last 7 days" use `--start-date-time 7d --end-date-time now`.',
  },
  // ─── Graph / OneNote: 5K library cap ─────────────────────────────────────
  // The recurring tenant gotcha — every OneNote read blocks once the
  // OneDrive doc library backing the user's notebooks exceeds 5000 items.
  // See `gotcha_onenote_5k_limit` in project memory.
  {
    source: 'graph',
    matchMessage: (m) => /OneNote service can't access the OneDrive document library|exceeds the 5,?000 item limit|library has too many items/i.test(m),
    hint: "Tenant-level gotcha (not a CLI bug): Graph blocks every OneNote read once the OneDrive document library backing the user's notebooks exceeds 5000 items. There is no per-request workaround — the tenant admin must move OneNote content into a separate document library or archive items. See project memory `gotcha_onenote_5k_limit`.",
  },
  // ─── Graph: $skip not supported ──────────────────────────────────────────
  {
    source: 'graph',
    matchMessage: (m) => /\$skip is not supported/i.test(m),
    hint: 'This endpoint rejects `$skip`. Paginate via the top-level `nextLink` cursor → `{read-bin} next-page --url <link>` instead of offsetting client-side.',
  },
  // ─── Graph: $search + $filter / $orderby combo ───────────────────────────
  {
    source: 'graph',
    matchMessage: (m) => /\$search.*\$(filter|orderby)|cannot.*combine.*\$search/i.test(m),
    hint: 'Graph rejects `$search` combined with `$filter` or `$orderby`. Drop the combined flag and either: (a) use the relevance ranking `$search` returns natively, or (b) switch to the `list-*` sibling that supports OData filtering without full-text search.',
  },
  // ─── Validation (Zod / CLI option parsing) ────────────────────────────────
  // FALLBACK rule — only fires for bare validation messages that have no
  // structured code AND no actionable advice already in the text. The
  // `hasActionableAdvice` check skips this rule when the use-case already
  // embedded a remedy (backtick-quoted command name) — preventing the
  // boilerplate "re-read the help" from overriding a per-command hint.
  {
    source: 'validation',
    matchMessage: (m) => (/^--[a-z][a-z0-9-]*\b/u.test(m) || m.startsWith('Validation error')) && !hasActionableAdvice(m),
    hint: 'CLI input failed schema validation. Re-read the per-command help (`{bin} <cmd> --help` or `{bin} docs <cmd>`) for the exact required flags and their types.',
  },
];

// "Already-actionable" detector: messages that name a sibling command in
// backticks (e.g. "Use `{read-bin} list-mail-messages` instead") don't need a
// generic hint piled on top — the remedy is in the message text. Used by the
// validation fallback rule below to avoid overriding per-command advice. The
// message is matched before its bin placeholders (`{bin}`, `{auth-bin}`,
// `{read-bin}`, `{write-bin}`; bin-names.ts) are filled (render-to-string.ts).
const ACTIONABLE_ADVICE = /`(\{(?:(?:auth|read|write)-)?bin\}\s+)?[a-z][a-z0-9-]+(\s+--[a-z-]+)?`/u;
const hasActionableAdvice = (message: string): boolean => ACTIONABLE_ADVICE.test(message);

const ruleMatches = (rule: HintRule, message: string, code: string | undefined): boolean => {
  if (rule.matchCode !== undefined && code !== undefined && rule.matchCode(code)) return true;
  if (rule.matchMessage !== undefined && rule.matchMessage(message)) return true;
  return false;
};

/**
 * First matching rule wins. Returns `undefined` when nothing in the table
 * matches — caller renders the bare error (the historical shape).
 */
export const findErrorHint = (message: string, code: string | undefined): ErrorHint | undefined => {
  for (const rule of HINT_RULES) {
    if (ruleMatches(rule, message, code)) return { hint: rule.hint, source: rule.source };
  }
  return undefined;
};
