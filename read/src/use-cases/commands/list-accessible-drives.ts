import { z } from 'zod';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { addEstimatedFileCounts } from './file-counts.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { missingField } from './missing-part.ts';
import type { MissingPart } from './missing-part.ts';
import { searchIndexTotal } from './search-index-total.ts';

/**
 * Enumerate every SharePoint / Teams / OneDrive document library the signed-in
 * user can reach. No single Graph endpoint answers this, so the command unions
 * the vectors the delegated Teams token can hit and dedupes by drive id:
 *
 *   - `/me/drives`                      → personal OneDrive(s)        [personal]
 *   - `/me/joinedTeams` → group drive   → Teams document libraries    [joinedTeam]
 *   - `/me/memberOf` (Unified groups) → group drive → SharePoint M365-group sites [memberOfGroup]
 *   - `/me/drive/sharedWithMe`          → drives behind shared items  [sharedWithMe]
 *                                         (catches direct-link-only sites the
 *                                          tenant search index misses)
 *
 * Each drive is tagged with the source(s) that surfaced it. Failures of a
 * single vector do not fail the command. Per-resource "can't reach this one"
 * failures (404 no drive, 403 access-denied / non-member channel, 423 locked
 * site, 400 stale id) stay out of `partialErrors[]`, which holds the actionable
 * failures (auth, throttling, 5xx, network). All of them but the 404 are named in
 * `missing[]`: a caller cannot tell a refused place from one that is not there.
 * `/me/followedSites` and `/sites/delta()` are deliberately avoided (they 403 on
 * this token).
 */

const GRAPH_PREFIX = 'https://graph.microsoft.com/v1.0';
const DEFAULT_MAX_GROUPS = 100;
const MAX_PAGES = 25;

type Source = 'activity' | 'channel' | 'joinedTeam' | 'memberOfGroup' | 'personal' | 'sharedWithMe' | 'siteLibrary';
type DriveResource = { readonly id?: string; readonly name?: string; readonly driveType?: string; readonly webUrl?: string; readonly quota?: { readonly used?: number } };
type Accumulator = { name: string; driveType: string; webUrl: string; groupId: string | null; size: number | null; readonly sources: Set<Source> };

const schema = z.object({
  maxGroups: z
    .string()
    .regex(/^[1-9]\d*$/, 'must be a positive integer')
    .optional(),
  countFiles: z.enum(['true', 'false']).optional(),
});

const stripPrefix = (nextLink: string): string => (nextLink.startsWith(`${GRAPH_PREFIX}/`) ? nextLink.slice(GRAPH_PREFIX.length) : nextLink);

// Follow @odata.nextLink (bounded) and concatenate every `value[]` page.
const listAll = async (graph: ReadGraph, firstPath: string): Promise<Result<ReadonlyArray<unknown>, GraphError>> => {
  const items: Array<unknown> = [];
  let path: string | undefined = firstPath;
  for (let page = 0; page < MAX_PAGES && path !== undefined; page += 1) {
    const res = await graph.get(path);
    if (!res.ok) return res;
    const body = res.value as { value?: ReadonlyArray<unknown>; '@odata.nextLink'?: string };
    if (Array.isArray(body.value)) items.push(...body.value);
    const next = body['@odata.nextLink'];
    path = typeof next === 'string' ? stripPrefix(next) : undefined;
  }
  return ok(items);
};

const idOf = (o: unknown): string | undefined => {
  if (o === null || typeof o !== 'object') return undefined;
  const id = (o as { id?: unknown }).id;
  return typeof id === 'string' ? id : undefined;
};

const isUnifiedGroup = (g: unknown): boolean => {
  if (g === null || typeof g !== 'object') return false;
  const types = (g as { groupTypes?: unknown }).groupTypes;
  return Array.isArray(types) && types.includes('Unified');
};

const driveValues = (body: unknown): ReadonlyArray<unknown> => {
  const value = (body as { value?: ReadonlyArray<unknown> } | null)?.value;
  return Array.isArray(value) ? value : [];
};

// The ids of drives, each with the name or the address to call it by when it refuses; the first one that is
// known stays.
type Named = Map<string, string | undefined>;

const addNamed = (named: Named, id: string, name: string | undefined): void => {
  named.set(id, named.get(id) ?? name);
};

const textOf = (value: unknown): string | undefined => (typeof value === 'string' && value !== '' ? value : undefined);

type SharedItem = { readonly webUrl?: unknown; readonly remoteItem?: { readonly webUrl?: unknown; readonly parentReference?: { readonly driveId?: unknown } } };

const sharedDrives = (body: unknown): Named => {
  const named: Named = new Map();
  for (const item of driveValues(body)) {
    const shared = item as SharedItem | null;
    const driveId = shared?.remoteItem?.parentReference?.driveId;
    if (typeof driveId === 'string') addNamed(named, driveId, textOf(shared?.remoteItem?.webUrl) ?? textOf(shared?.webUrl));
  }
  return named;
};

// A per-resource sub-call failure that just means "you can't reach this one": no provisioned
// drive (404), access denied / not a channel member (403), an admin-locked site (423), or an
// unresolvable/stale id (400). These are expected during the broad fan-out, so they stay out of
// partialErrors[], which holds the actionable failures (auth, throttling, 5xx, network).
const isUnreachable = (e: GraphError): e is Extract<GraphError, { readonly type: 'api_error' }> => e.type === 'api_error' && [400, 403, 404, 423].includes(e.status);

// What a drive was looked for by, and what to call it when it is not given.
type Asked = { readonly source: string; readonly foundBy: ReadonlyArray<Source>; readonly name?: string };

type LeftOut = MissingPart & Pick<Asked, 'foundBy' | 'source'>;

type Gaps = { readonly partialErrors: PartialErrors; readonly leftOut: LeftOut[] };

// A 404 is no gap: there is no library behind the group, or the thing is gone.
const recordFailure = ({ partialErrors, leftOut }: Gaps, { source, foundBy, name }: Asked, error: GraphError): void => {
  if (!isUnreachable(error)) partialErrors.push({ source, error });
  else if (error.status !== 404) leftOut.push({ part: 'drive', reason: 'refused', name: name ?? source, source, foundBy, error });
};

// One entry for each place that was refused, without the drives that another way gave after all. The refusal of
// a group, a team or a channel does not tell which drive is behind it, so that place stays named.
const stillLeftOut = (leftOut: ReadonlyArray<LeftOut>, drives: ReadonlyMap<string, unknown>): ReadonlyArray<LeftOut> => {
  const bySource = new Map<string, LeftOut>();
  for (const one of leftOut) {
    const before = bySource.get(one.source);
    bySource.set(one.source, before === undefined ? one : { ...before, foundBy: [...before.foundBy, ...one.foundBy] });
  }
  for (const id of drives.keys()) bySource.delete(`/drives/${id}`);
  return [...bySource.values()];
};

// `size` (total bytes used, recursive) comes free from the drive resource's
// default `quota` — every drive endpoint we already call returns it, so no
// extra request. Absent for the rare drive without a quota facet.
const driveSize = (d: DriveResource): number | null => (typeof d.quota?.used === 'number' ? d.quota.used : null);

const newAccumulator = (drive: DriveResource, source: Source, groupId: string | null): Accumulator => ({
  name: drive.name ?? '',
  driveType: drive.driveType ?? '',
  webUrl: drive.webUrl ?? '',
  groupId,
  size: driveSize(drive),
  sources: new Set([source]),
});

const upsert = (drives: Map<string, Accumulator>, drive: DriveResource, source: Source, groupId: string | null): void => {
  const id = drive.id;
  if (typeof id !== 'string') return;
  const cur = drives.get(id);
  if (cur === undefined) {
    drives.set(id, newAccumulator(drive, source, groupId));
    return;
  }
  cur.sources.add(source);
  fillGaps(cur, drive, groupId);
};

// A later vector fills what an earlier one left empty, never overwrites it.
const fillGaps = (cur: Accumulator, drive: DriveResource, groupId: string | null): void => {
  if (cur.groupId === null && groupId !== null) cur.groupId = groupId;
  if (cur.name === '' && typeof drive.name === 'string') cur.name = drive.name;
  if (cur.driveType === '' && typeof drive.driveType === 'string') cur.driveType = drive.driveType;
  if (cur.webUrl === '' && typeof drive.webUrl === 'string') cur.webUrl = drive.webUrl;
};

// Private/shared channels keep their files in their own SharePoint sites, not the
// parent team's default drive — so only those need separate enumeration.
const isPrivateOrShared = (ch: unknown): boolean => {
  if (ch === null || typeof ch !== 'object') return false;
  const t = (ch as { membershipType?: unknown }).membershipType;
  return t === 'private' || t === 'shared';
};

const folderDriveId = (body: unknown): string | undefined => {
  const driveId = (body as { parentReference?: { driveId?: unknown } } | null)?.parentReference?.driveId;
  return typeof driveId === 'string' ? driveId : undefined;
};

type PartialErrors = Array<{ readonly source: string; readonly error: GraphError }>;

// Add `source` to drives already discovered by another vector.
const tagKnown = (drives: Map<string, Accumulator>, ids: Iterable<string>, source: Source): void => {
  for (const id of ids) {
    const cur = drives.get(id);
    if (cur !== undefined) cur.sources.add(source);
  }
};

// Resolve `/drives/{id}` for ids not yet known, capped at `maxGroups`. Returns true if the cap was hit.
const enrichUnknownDrives = async (graph: ReadGraph, named: Named, source: Source, drives: Map<string, Accumulator>, maxGroups: number, gaps: Gaps): Promise<boolean> => {
  const unknown = [...named.keys()].filter((id) => !drives.has(id));
  const capped = unknown.slice(0, maxGroups);
  const results = await Promise.all(capped.map((id) => graph.get(`/drives/${id}`)));
  capped.forEach((id, i) => {
    const r = results[i];
    if (r === undefined) return;
    if (r.ok) upsert(drives, r.value as DriveResource, source, null);
    else recordFailure(gaps, { source: `/drives/${id}`, foundBy: [source], name: named.get(id) }, r.error);
  });
  return unknown.length > maxGroups;
};

const nameOf = (o: unknown): string | undefined => textOf((o as { readonly displayName?: unknown } | null)?.displayName);

const joinedName = (team: string | undefined, channel: string | undefined): string | undefined =>
  team === undefined || channel === undefined ? (channel ?? team) : `${team} / ${channel}`;

// Collect drive ids behind every private/shared channel of the given teams: list channels,
// then resolve each non-standard channel's files folder to its backing drive id.
const collectChannelDrives = async (
  graph: ReadGraph,
  teamIds: ReadonlyArray<string>,
  groupNames: Named,
  maxGroups: number,
  gaps: Gaps
): Promise<{ named: Named; truncated: boolean }> => {
  const lists = await Promise.all(teamIds.map((id) => listAll(graph, `/teams/${id}/channels?$select=id,displayName,membershipType`)));
  const refs: Array<{ teamId: string; channelId: string; name: string | undefined }> = [];
  teamIds.forEach((teamId, i) => {
    const r = lists[i];
    if (r === undefined) return;
    if (!r.ok) {
      recordFailure(gaps, { source: `/teams/${teamId}/channels`, foundBy: ['channel'], name: groupNames.get(teamId) }, r.error);
      return;
    }
    for (const ch of r.value) {
      const channelId = isPrivateOrShared(ch) ? idOf(ch) : undefined;
      if (channelId !== undefined) refs.push({ teamId, channelId, name: joinedName(groupNames.get(teamId), nameOf(ch)) });
    }
  });
  const capped = refs.slice(0, maxGroups);
  const folders = await Promise.all(capped.map((c) => graph.get(`/teams/${c.teamId}/channels/${c.channelId}/filesFolder`)));
  const named: Named = new Map();
  capped.forEach((c, i) => {
    const r = folders[i];
    if (r === undefined) return;
    if (!r.ok) {
      recordFailure(gaps, { source: `/teams/${c.teamId}/channels/${c.channelId}/filesFolder`, foundBy: ['channel'], name: c.name }, r.error);
      return;
    }
    const driveId = folderDriveId(r.value);
    if (driveId !== undefined) addNamed(named, driveId, c.name);
  });
  return { named, truncated: refs.length > maxGroups };
};

// Activity signals: drives behind files the user recently used / follows / that trend around
// them. Surfaces secondary libraries and active sites that pure membership/sharing can miss.
const ACTIVITY_PATHS = ['/me/drive/recent', '/me/drive/following', '/me/insights/trending', '/me/insights/used', '/me/insights/shared'] as const;

// driveItems carry parentReference.driveId; insights items carry resourceReference.id = "drives/{driveId}/items/…".
const itemDriveId = (item: unknown): string | undefined => {
  if (item === null || typeof item !== 'object') return undefined;
  const parentId = (item as { parentReference?: { driveId?: unknown } }).parentReference?.driveId;
  if (typeof parentId === 'string') return parentId;
  const refId = (item as { resourceReference?: { id?: unknown } }).resourceReference?.id;
  if (typeof refId !== 'string') return undefined;
  const match = refId.match(/(?:^|\/)drives\/(b![^/]+)/);
  return match === null ? undefined : match[1];
};

type ActivityItem = { readonly webUrl?: unknown; readonly resourceReference?: { readonly webUrl?: unknown } };

const itemAddress = (item: unknown): string | undefined => textOf((item as ActivityItem).webUrl) ?? textOf((item as ActivityItem).resourceReference?.webUrl);

const collectActivityDrives = async (graph: ReadGraph, gaps: Gaps): Promise<Named> => {
  const results = await Promise.all(ACTIVITY_PATHS.map((p) => listAll(graph, p)));
  const named: Named = new Map();
  ACTIVITY_PATHS.forEach((p, i) => {
    const r = results[i];
    if (r === undefined) return;
    if (!r.ok) {
      recordFailure(gaps, { source: p, foundBy: ['activity'] }, r.error);
      return;
    }
    for (const item of r.value) {
      const id = itemDriveId(item);
      if (id !== undefined) addNamed(named, id, itemAddress(item));
    }
  });
  return named;
};

// The group/site vectors only surface a site's DEFAULT library. Path-address each known
// SharePoint site (from a drive's webUrl) and enumerate ALL its document libraries.
const siteAddress = (webUrl: string): string | undefined => {
  const match = webUrl.match(/^https:\/\/([^/]+)\/sites\/([^/]+)/);
  return match === null ? undefined : `${match[1]}:/sites/${match[2]}:`;
};

const addSiteLibraries = async (graph: ReadGraph, drives: Map<string, Accumulator>, maxGroups: number, gaps: Gaps): Promise<boolean> => {
  const sites = new Set<string>();
  for (const acc of drives.values()) {
    const addr = siteAddress(acc.webUrl);
    if (addr !== undefined) sites.add(addr);
  }
  const capped = [...sites].slice(0, maxGroups);
  const results = await Promise.all(capped.map((addr) => graph.get(`/sites/${addr}/drives`)));
  capped.forEach((addr, i) => {
    const r = results[i];
    if (r === undefined) return;
    if (!r.ok) {
      recordFailure(gaps, { source: `/sites/${addr}/drives`, foundBy: ['siteLibrary'], name: `https://${addr.replaceAll(':', '')}` }, r.error);
      return;
    }
    for (const lib of driveValues(r.value)) {
      const libId = idOf(lib);
      if (libId !== undefined && !drives.has(libId)) upsert(drives, lib as DriveResource, 'siteLibrary', null);
    }
  });
  return sites.size > maxGroups;
};

// The ids of a listing's items that pass `keep`; none when the listing failed.
const idSet = (listed: Result<ReadonlyArray<unknown>, GraphError>, keep: (item: unknown) => boolean): Set<string> => {
  const ids = new Set<string>();
  if (!listed.ok) return ids;
  for (const item of listed.value) {
    const id = keep(item) ? idOf(item) : undefined;
    if (id !== undefined) ids.add(id);
  }
  return ids;
};

const groupNames = (listings: ReadonlyArray<Result<ReadonlyArray<unknown>, GraphError>>): Named => {
  const names: Named = new Map();
  for (const group of listings.flatMap((listed) => (listed.ok ? listed.value : []))) addNamed(names, idOf(group) ?? '', nameOf(group));
  return names;
};

// The default drive of each team and member group, tagged by how the group was found.
const addGroupDrives = async (
  graph: ReadGraph,
  groupIds: ReadonlyArray<string>,
  found: { readonly teamIds: ReadonlySet<string>; readonly memberIds: ReadonlySet<string>; readonly names: Named },
  drives: Map<string, Accumulator>,
  gaps: Gaps
): Promise<void> => {
  const groupDriveResults = await Promise.all(groupIds.map((id) => graph.get(`/groups/${id}/drive`)));
  groupIds.forEach((id, i) => {
    const r = groupDriveResults[i];
    if (r === undefined) return;
    if (r.ok) {
      if (found.teamIds.has(id)) upsert(drives, r.value as DriveResource, 'joinedTeam', id);
      if (found.memberIds.has(id)) upsert(drives, r.value as DriveResource, 'memberOfGroup', id);
    } else {
      const foundBy: ReadonlyArray<Source> = [...(found.teamIds.has(id) ? (['joinedTeam'] as const) : []), ...(found.memberIds.has(id) ? (['memberOfGroup'] as const) : [])];
      recordFailure(gaps, { source: `/groups/${id}/drive`, foundBy, name: found.names.get(id) }, r.error);
    }
  });
};

const driveRows = (drives: ReadonlyMap<string, Accumulator>): Array<{ readonly id: string } & Record<string, unknown>> =>
  [...drives.entries()]
    .map(([id, d]) => ({
      id,
      name: d.name,
      driveType: d.driveType,
      webUrl: d.webUrl,
      sources: [...d.sources].sort((a, b) => a.localeCompare(b)),
      ...(d.groupId !== null ? { groupId: d.groupId } : {}),
      ...(d.size !== null ? { size: d.size } : {}),
    }))
    .sort((a, b) => a.id.localeCompare(b.id));

const driveListEnvelope = (
  value: ReadonlyArray<unknown>,
  fileEstimate: number | undefined,
  truncated: boolean,
  partialErrors: PartialErrors,
  missing: ReadonlyArray<MissingPart>
): Record<string, unknown> => ({
  value,
  count: value.length,
  ...(fileEstimate !== undefined ? { fileEstimate } : {}),
  ...(truncated ? { truncated: true } : {}),
  ...(partialErrors.length > 0 ? { partialErrors } : {}),
  ...missingField(missing),
});

// The fourth to seventh vectors, in order. True when any of them hit the cap.
const addDiscoveredDrives = async (
  graph: ReadGraph,
  seeds: { readonly shared: Named; readonly channelTeamIds: ReadonlyArray<string>; readonly names: Named },
  drives: Map<string, Accumulator>,
  maxGroups: number,
  gaps: Gaps
): Promise<boolean> => {
  tagKnown(drives, seeds.shared.keys(), 'sharedWithMe');
  const sharedCapHit = await enrichUnknownDrives(graph, seeds.shared, 'sharedWithMe', drives, maxGroups, gaps);

  // Fifth vector: private/shared channel drives (their own sites, not /groups/{id}/drive).
  const channels = await collectChannelDrives(graph, seeds.channelTeamIds, seeds.names, maxGroups, gaps);
  tagKnown(drives, channels.named.keys(), 'channel');
  const channelCapHit = await enrichUnknownDrives(graph, channels.named, 'channel', drives, maxGroups, gaps);

  // Sixth vector: drives behind recently-used / followed / trending items (activity signals).
  const active = await collectActivityDrives(graph, gaps);
  tagKnown(drives, active.keys(), 'activity');
  const activityCapHit = await enrichUnknownDrives(graph, active, 'activity', drives, maxGroups, gaps);

  // Seventh vector: every OTHER document library of each known SharePoint site (not just the default).
  const siteCapHit = await addSiteLibraries(graph, drives, maxGroups, gaps);
  return sharedCapHit || channels.truncated || channelCapHit || activityCapHit || siteCapHit;
};

// With no drive found, the first failure is the answer; undefined when nothing failed.
const firstFailure = (partialErrors: PartialErrors): GraphError | undefined =>
  partialErrors.length > 0 ? (partialErrors[0]?.error ?? { type: 'api_error', status: 500, message: 'all drive-discovery sub-requests failed' }) : undefined;

const execute = async (graph: ReadGraph, params: Record<string, string>): Promise<Result<unknown, GraphError>> => {
  const parsed = schema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  const maxGroups = Number(parsed.data.maxGroups ?? String(DEFAULT_MAX_GROUPS));

  const [personalR, teamsR, groupsR, sharedR] = await Promise.all([
    listAll(graph, '/me/drives'),
    listAll(graph, '/me/joinedTeams'),
    listAll(graph, '/me/memberOf/microsoft.graph.group?$select=id,displayName,groupTypes'),
    graph.get('/me/drive/sharedWithMe'),
  ]);

  const partialErrors: PartialErrors = [];
  const gaps: Gaps = { partialErrors, leftOut: [] };
  const recordRoot = (source: string, r: Result<unknown, GraphError>): void => {
    if (!r.ok) partialErrors.push({ source, error: r.error });
  };
  recordRoot('/me/drives', personalR);
  recordRoot('/me/joinedTeams', teamsR);
  recordRoot('/me/memberOf', groupsR);
  recordRoot('/me/drive/sharedWithMe', sharedR);

  const drives = new Map<string, Accumulator>();
  if (personalR.ok) for (const d of personalR.value) upsert(drives, d as DriveResource, 'personal', null);

  const teamIds = idSet(teamsR, () => true);
  const memberIds = idSet(groupsR, isUnifiedGroup);

  const names = groupNames([teamsR, groupsR]);
  const allGroupIds = [...new Set([...teamIds, ...memberIds])];
  const groupIds = allGroupIds.slice(0, maxGroups);
  let truncated = allGroupIds.length > maxGroups;

  await addGroupDrives(graph, groupIds, { teamIds, memberIds, names }, drives, gaps);

  const shared: Named = sharedR.ok ? sharedDrives(sharedR.value) : new Map();
  const channelTeamIds = groupIds.filter((id) => teamIds.has(id));
  if (await addDiscoveredDrives(graph, { shared, channelTeamIds, names }, drives, maxGroups, gaps)) truncated = true;

  const baseValue = driveRows(drives);

  const failure = baseValue.length === 0 ? firstFailure(partialErrors) : undefined;
  if (failure !== undefined) return err(failure);

  // Opt-in (`--count-files true`): one path-scoped driveItem Search query per drive → `estimatedFileCount`.
  const missing: MissingPart[] = [...stillLeftOut(gaps.leftOut, drives)];
  const value = parsed.data.countFiles === 'true' ? await addEstimatedFileCounts(graph, baseValue, (e) => (e as { webUrl?: string }).webUrl, { missing }) : baseValue;

  // Best-effort index-wide file count (driveItems) for context — NOT scoped to the drives above.
  const fileEstimate = await searchIndexTotal(graph, 'driveItem', '*', missing);

  return ok(driveListEnvelope(value, fileEstimate, truncated, partialErrors, missing));
};

const meta: ReadCommandMeta = {
  summary:
    'Enumerate every drive (document library) the signed-in user can reach — personal OneDrive(s), Teams libraries, SharePoint M365-group sites, drives behind files shared with the user, private/shared Teams channel sites, drives behind recently-used / followed / trending items (activity signals), AND every NON-default document library of each discovered SharePoint site — by unioning `/me/drives`, `/me/joinedTeams`, `/me/memberOf` (Unified groups → `/groups/{id}/drive`), `/me/drive/sharedWithMe`, per-team `/teams/{id}/channels` → `/channels/{ch}/filesFolder` (private/shared channels only — their files live in their own site, not the team default drive), `/me/drive/recent` + `/me/drive/following` + `/me/insights/{trending,used,shared}`, and a path-addressed `/sites/{host}:/sites/{name}:/drives` per discovered site (catches secondary libraries like "Teams Wiki Data" the default-drive vectors miss). Unlike `search-sharepoint-sites-by-name` (which relies on the tenant search index and misses direct-link-only sites + OneDrives), these vectors surface drives the search index never returns; the index in turn returns sites you can open but are not a member of, so the *union of both commands* is the practical maximum on a delegated token. Each drive is tagged with the `sources[]` that found it (a drive can have several). A place that Graph refused is not in `value[]`, and `missing[]` names it with the status (403 access-denied / non-member private channel, 423 admin-locked site, 400 stale/unresolvable id); a 404 (no drive) is not named. Actionable failures (auth, throttling, 5xx, network) appear in `partialErrors[]`. Fans out one `/groups/{id}/drive` + one `/teams/{id}/channels` call per joined team + member group, a `filesFolder` call per private/shared channel, five fixed activity calls, and one `/sites/{id}/drives` call per discovered site (all capped by `--max-groups`, default 100; raise carefully — large memberships can hit 429 throttling). `/me/followedSites` is not used — it 403s on this token. Loop workspaces are not in this union: their container drives cannot be listed on a delegated token (the containers endpoint answers 403), so find a workspace through `search-all-files` with the query `filetype:loop` and take `parentReference.driveId` from a hit.',
  category: 'drive',
  graphMethod: 'GET',
  graphPathTemplate:
    '/me/drives + /me/joinedTeams + /me/memberOf + /me/drive/sharedWithMe + per-group /groups/<id>/drive + per-team /teams/<id>/channels/<ch>/filesFolder + /me/drive/recent + /me/drive/following + /me/insights/<trending|used|shared> + per-site /sites/<host>:/sites/<name>:/drives',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/drive-list',
  options: [
    {
      name: 'max-groups',
      key: 'maxGroups',
      required: false,
      description:
        'Safety cap on each fan-out (positive integer; default 100): the per-group `/groups/{id}/drive` calls, the per-team `/teams/{id}/channels` enumeration, the per-private/shared-channel `filesFolder` lookups, the per-site `/sites/{id}/drives` enumeration, and the `/drives/{id}` enrichment for shared-, channel-, and activity-only drives. A user in hundreds of teams/groups/sites would otherwise issue hundreds of parallel requests (429 risk). When any cap is hit the response carries `truncated: true`.',
      argumentHint: { kind: 'magicValue', values: ['100'] },
    },
    {
      name: 'count-files',
      key: 'countFiles',
      required: false,
      description:
        "Pass `--count-files true` to add `estimatedFileCount` to each drive — the Microsoft Search index's security-trimmed `driveItem` total (files + folders) scoped to that drive's `webUrl` via KQL `path:`. OFF by default because it issues ONE extra Search query per drive (chunked, capped at 200) — a real fan-out with 429-throttling risk on large drive sets. It is an estimate, not an exact count.",
    },
  ],
  example: '{read-bin} list-accessible-drives --output json',
  responseShape:
    '`{ value: [{ id, name, driveType, webUrl, sources: ["activity"|"channel"|"joinedTeam"|"memberOfGroup"|"personal"|"sharedWithMe"|"siteLibrary"], groupId?, size?, estimatedFileCount? }], count, fileEstimate?, truncated?: true, partialErrors?: [{ source, error }], missing? }`. `estimatedFileCount` appears only with `--count-files true` — the security-trimmed `driveItem` (files+folders) estimate scoped to each drive, omitted past the 200-drive count cap or when the per-drive query fails. `value[]` is deduped by drive `id` and sorted by id; `sources[]` lists every vector that surfaced the drive (`channel` = a private/shared Teams channel files folder; `activity` = a recently-used / followed / trending item drive; `siteLibrary` = a non-default document library of a discovered site); `groupId` is present only for Teams/group drives. `size` (when present) is the drive\'s total bytes used (`quota.used`, recursive) — surfaced free from the drive resource, omitted for the rare drive without a quota facet; it is a data-volume signal, not a file count. `fileEstimate` (best-effort, omitted if the extra query fails) is the Microsoft Search index\'s security-trimmed `driveItem` count — roughly how many files+folders you can access across ALL of SharePoint/OneDrive; it is INDEX-WIDE, not limited to the `value[]` drives above. `truncated: true` means a `--max-groups` cap was hit — raise it to see more. `partialErrors[]` (present only when something actionable failed) names each vector/group/channel/site whose sub-call returned an actionable error (auth, throttling, 5xx, network); the results 400, 403 and 423 are in `missing[]`, and a 404 (no drive) is not named. `missing[]` names each place that was refused: `{ part: "drive", reason: "refused", name, source, foundBy, error }` — `name` is the name of the team, group or channel or the address of the shared or used item, else the path; `source` is the path that was asked, with the id; `foundBy[]` uses the words of `sources[]`; `error.status` is the status. A drive that another way gave after all is not named. A refused group, team or channel stays named also when its library came another way, because the refusal does not tell which library it is. `missing[]` also names each number that was refused: `{ part: "value", reason: "refused", name: "fileEstimate", error }`, and with `--count-files true` `{ part: "file-count", reason: "refused", name: <webUrl>, error }` for each refused count and `{ part: "file-count", reason: "limit", count, read }` for the rows past the cap.',
  effect: 'read',
  scopesRequired: ['Team.ReadBasic.All', 'Group.Read.All', 'Sites.Read.All', 'Files.Read', 'Channel.ReadBasic.All'],
};

export { execute, meta, schema };
