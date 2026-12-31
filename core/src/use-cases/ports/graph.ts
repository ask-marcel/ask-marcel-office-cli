import type { AttachmentFile, AttachmentTarget, UploadedAttachment } from '../../domain/attachment-upload.ts';
import type { GraphError } from '../../domain/graph-error.ts';
import type { ReadOnlyPost } from '../../domain/read-only-post.ts';
import type { Result } from '../../domain/result.ts';
import type { SharePointHost } from '../../domain/sharepoint-host.ts';
import type { TenantId } from '../../domain/tenant-id.ts';

/*
 * The graph a read command gets (package split, D9): every GET tier (basic,
 * elevated, guest, the chat substrate, bytes) and a POST that reaches only the
 * two endpoints that change nothing. It has no put, patch, delete or upload
 * session. The POST path is checked by its type and again at run time, so a
 * cast cannot turn a read into a write.
 */

// A path of the SharePoint REST API, and how its answer is read. The fixed
// start keeps the host of the request the host that was checked.
type SharePointApiPath = `/_api/${string}` | `/${'personal' | 'sites' | 'teams'}/${string}/_api/web/${string}`;
type SharePointBody = 'json' | 'text';

type FetchUrlOptions = { readonly firstByteOnly?: boolean };

type ReadGraph = {
  /**
   * `extraHeaders` lets a caller add request headers Graph requires on
   * specific endpoints — currently the only documented use is
   * `Prefer: odata.maxpagesize=N` on the calendar/mail delta endpoints,
   * which reject `$top` as a query parameter. Auth + content-type are
   * always set internally.
   */
  get: (path: string, extraHeaders?: Record<string, string>) => Promise<Result<unknown, GraphError>>;
  /**
   * Same JSON-GET shape as `get`, but signs the request with the
   * elevated Graph token (M365ChatClient). Used by commands the Teams
   * web client token cannot reach — currently `list-chats` and
   * `get-chat`, which need `Chat.ReadBasic` (only present on the
   * elevated token).
   */
  getElevated: (path: string) => Promise<Result<unknown, GraphError>>;
  /**
   * JSON-GET signed with a PARTNER tenant's guest token instead of the home
   * token. Required for any path that touches a tenant the user is only a guest
   * in: home-tenant Graph cannot mint a SharePoint token for a foreign tenant,
   * so those calls die at `401 invalidAudienceUri` no matter which home tier
   * signs them.
   *
   * Get the `tenantId` from `resolve-drive-share-link` (it discovers it from the
   * sharing URL) or from the caller's `--tenant-id`.
   */
  getGuest: (path: string, tenantId: TenantId) => Promise<Result<unknown, GraphError>>;
  /**
   * Binary twin of `getGuest`: follows the Graph 302 to the partner tenant's CDN
   * and returns the bytes. The `fetchUrl` allow-list already admits any
   * `*.sharepoint.com` / `*.svc.ms` host, so a partner tenant's download URL
   * needs no special casing.
   */
  getBinaryGuest: (path: string, tenantId: TenantId) => Promise<Result<unknown, GraphError>>;
  /**
   * Resolves a SharePoint host to the Entra tenant that owns it, via the tenant's
   * public OIDC discovery document. Unauthenticated: it asks "who owns this
   * host?", not "what may I read?".
   *
   * This is what makes a bare sharing URL enough to cross tenants — the URL
   * carries the host, the host names the tenant, and the tenant is the one thing
   * `driveId` + `itemId` do not tell you.
   */
  discoverTenantId: (spoHost: string) => Promise<Result<TenantId, GraphError>>;
  /**
   * JSON-GET against the Teams chat substrate (post-2026-05:
   * `teams.microsoft.com/api/csa/<region>/api/v{N}/...` — see
   * `gotcha_chatsvcagg_substrate_moved` in memory for the migration
   * away from `chatsvcagg.teams.microsoft.com`). Signs the request
   * with the chatsvcagg-audience bearer captured at login (same Teams
   * web client identity as `get`, different audience), and injects the
   * cached substrate region between the host and `path`. Used by
   * commands that need to read chat message BODIES, which the basic
   * Graph token cannot reach (`Chat.Read*` scopes are missing).
   *
   * `path` MUST start with `/api/v{N}/...` — the host + `/api/csa/<region>`
   * prefix are added by this client.
   */
  teamsChat: (path: string) => Promise<Result<unknown, GraphError>>;
  /**
   * JSON-GET against the Teams IC3 chat-message substrate at
   * `teams.microsoft.com/api/chatsvc/<region>/v1/...`. Same host as
   * `teamsChat` but a DIFFERENT path prefix AND a different bearer
   * audience (`https://ic3.teams.office.com` instead of
   * `https://chatsvcagg.teams.microsoft.com`). The path supports
   * `syncState` + `startTime` pagination — unlocking arbitrary-depth
   * chat-history reads beyond the chatsvcagg 200-message cap (see
   * `gotcha_chatsvcagg_substrate_moved` in memory). Used by
   * `list-teams-chat-history`.
   *
   * `path` MUST start with `/v1/...` (e.g. `/v1/users/ME/conversations/{id}/messages?startTime=...`)
   * — the host + `/api/chatsvc/<region>` prefix are added here.
   */
  teamsChatIc3: (path: string) => Promise<Result<unknown, GraphError>>;
  /**
   * A pasted chat image from Teams' media service (`*.asm.skype.com`,
   * `*.asyncgw.teams.microsoft.com`), read with the IC3 bearer, the only token it
   * accepts (probed 2026-09-27: 200 with it, 401 with every other). The URL comes
   * out of message content, so any other host, or plain http, is refused before a
   * request is made. Answers `{ contentType, size, base64 }`.
   */
  teamsChatMedia: (url: string) => Promise<Result<unknown, GraphError>>;
  /**
   * A query sent as a POST: a Microsoft Search query or a free/busy schedule.
   * No other path is accepted, by type or at run time.
   */
  post: ReadOnlyPost;
  getBinary: (path: string) => Promise<Result<unknown, GraphError>>;
  /**
   * Same shape as `getBinary` but signs the request with an "elevated"
   * Graph token (issued for an app on Microsoft's ODSP
   * `logicalPermissions` allow-list — e.g., M365ChatClient). Used by
   * the historical-version commands which the Teams web client token
   * cannot fetch (403 logicalPermissionAccessDenied).
   */
  getBinaryElevated: (path: string) => Promise<Result<unknown, GraphError>>;
  /**
   * Auth-less fetch of an arbitrary URL whose host MUST be on the
   * Microsoft allow-list. Used to follow `@microsoft.graph.downloadUrl`
   * 302 redirects (CDN-signed URLs) that the format-conversion
   * commands sometimes get back from Graph instead of inline bytes.
   *
   * With `firstByteOnly` it asks for one byte, to see if the download is
   * allowed: it reads no content, and any answer but a 206 is an error.
   */
  fetchUrl: (url: string, options?: FetchUrlOptions) => Promise<Result<unknown, GraphError>>;
  /**
   * GET on the REST API of one SharePoint host, signed with a token of that
   * host: for what Graph does not have (the transcripts of a recording). Its
   * errors quote nothing of the answer, which can hold a download secret.
   *
   * Optional: a graph built on a `TokenSource` alone has no SharePoint token,
   * so it has no such member (`createReadGraph` takes the source as its third
   * argument).
   */
  getSharePoint?: (host: SharePointHost, path: SharePointApiPath, body: SharePointBody) => Promise<Result<unknown, GraphError>>;
};

/*
 * The graph a write command gets (package split, D9): the basic tier only,
 * which is all the write commands sign with. It reads as they need (JSON,
 * bytes, the CDN follow) and adds post, patch, put and delete. Read code never
 * imports this module (eslint.config.js), so a read-only build carries none of
 * it (scripts/check-read-bundle.ts).
 */

/**
 * What a change can carry besides its body. `ifMatch` is the ETag of the item
 * the caller read (its `@odata.etag`), sent as `If-Match`: Planner refuses a
 * PATCH or a DELETE without it. A create (POST) needs none, so `post` takes none.
 */
type WriteOptions = { readonly ifMatch?: string };

/**
 * A PATCH can also ask for Graph beta (`api: 'beta'`). Only the paths on the
 * beta allow-list may (domain/beta-patch.ts: the details of a Planner task, for
 * the HTML `notes`); any other path asked for beta is refused before any request.
 * `representation: true` sends `Prefer: return=representation`: Planner then
 * answers the item as it keeps it after the change, with its new ETag.
 */
type PatchOptions = WriteOptions & { readonly api?: 'beta'; readonly representation?: boolean };

/** `onAccepted` is called when Graph has accepted the action: a failure after that does not mean that nothing was made. */
type LongActionOptions = { readonly onAccepted?: () => void };

type WriteGraph = {
  get: (path: string, extraHeaders?: Record<string, string>) => Promise<Result<unknown, GraphError>>;
  getBinary: (path: string) => Promise<Result<unknown, GraphError>>;
  fetchUrl: (url: string) => Promise<Result<unknown, GraphError>>;
  post: (path: string, body: unknown) => Promise<Result<unknown, GraphError>>;
  /**
   * A POST that starts a long action of Graph (the copy of a drive item):
   * Graph answers 202 with a monitor URL, and this polls the monitor until the
   * action completes (the answer of the monitor, with its `resourceId`), fails,
   * or passes the deadline (`long_action_still_running`).
   */
  postAndWait: (path: string, body: unknown, options?: LongActionOptions) => Promise<Result<unknown, GraphError>>;
  patch: (path: string, body: unknown, options?: PatchOptions) => Promise<Result<unknown, GraphError>>;
  /**
   * Upload bytes to a drive item. `basePath` is the bare driveItem
   * path (e.g. `/me/drive/root:/.ask-marcel-temp/abc.rtf`) — `put()`
   * appends `:/content` for the simple ≤4 MiB sync path or
   * `:/createUploadSession` for the chunked-session path internally
   * based on `body.byteLength`. No upper file-size limit beyond the
   * user's OneDrive quota.
   */
  put: (basePath: string, body: Uint8Array, contentType?: string) => Promise<Result<unknown, GraphError>>;
  delete: (path: string, options?: WriteOptions) => Promise<Result<unknown, GraphError>>;
  /**
   * Attach a file to an unsent mail draft or a To Do task: one POST under 3 MB,
   * an upload session from 3 MB, up to the limit of the target
   * (domain/attachment-upload.ts). Answers the attachment made.
   */
  uploadAttachment: (target: AttachmentTarget, file: AttachmentFile) => Promise<Result<UploadedAttachment, GraphError>>;
};

export type { FetchUrlOptions, LongActionOptions, PatchOptions, ReadGraph, SharePointApiPath, SharePointBody, WriteGraph, WriteOptions };
