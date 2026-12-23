import { z } from 'zod';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ReadCommand, ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { addEstimatedFileCounts } from './file-counts.ts';
import { filterOutArchivedSites } from './filter-archived-sites.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { missingField } from './missing-part.ts';
import type { MissingPart } from './missing-part.ts';
import { searchIndexTotal } from './search-index-total.ts';

/**
 * Enumerate every SharePoint site the signed-in user can access via the Microsoft
 * Search index. `search-sharepoint-sites-by-name` uses `GET /sites?search=`, which
 * returns a single capped page (no `@odata.nextLink`). The Search API
 * (`POST /search/query`, entityTypes: ['site']) exposes the FULL security-trimmed
 * index and reports `total` + `moreResultsAvailable`, so this command deep-pages it
 * with `from`/`size` until the index is exhausted (or a page ceiling is hit),
 * deduping site resources by id. Pairs with `list-accessible-drives` (membership /
 * sharing / channels) — the union of the two is the practical delegated maximum.
 */

const PAGE_SIZE = 25;
const MAX_PAGES = 60;

const schema = z.object({ query: z.string().min(1).optional(), countFiles: z.enum(['true', 'false']).optional() });

type Hit = { readonly resource?: unknown };
type HitsContainer = { readonly total?: unknown; readonly moreResultsAvailable?: unknown; readonly hits?: ReadonlyArray<Hit> };
type SearchResponse = { readonly value?: ReadonlyArray<{ readonly hitsContainers?: ReadonlyArray<HitsContainer> }> };

const firstContainer = (body: unknown): HitsContainer | undefined => (body as SearchResponse | null)?.value?.[0]?.hitsContainers?.[0];

const siteId = (resource: unknown): string | undefined => {
  if (resource === null || typeof resource !== 'object') return undefined;
  const id = (resource as { id?: unknown }).id;
  return typeof id === 'string' ? id : undefined;
};

const siteWebUrl = (resource: unknown): string | undefined => {
  if (resource === null || typeof resource !== 'object') return undefined;
  const url = (resource as { webUrl?: unknown }).webUrl;
  return typeof url === 'string' ? url : undefined;
};

// Keeps each hit's site the first time its id is seen.
const addUnseenSites = (hits: ReadonlyArray<Hit>, seen: Set<string>, value: Array<unknown>): void => {
  for (const hit of hits) {
    const id = siteId(hit.resource);
    if (id !== undefined && !seen.has(id)) {
      seen.add(id);
      value.push(hit.resource);
    }
  }
};

// Deep-pages the site index, deduped by id. A failure past the first page truncates.
const searchSites = async (graph: ReadGraph, queryString: string): Promise<Result<{ readonly value: ReadonlyArray<unknown>; readonly truncated: boolean }, GraphError>> => {
  const seen = new Set<string>();
  const value: Array<unknown> = [];
  let truncated = false;
  for (let page = 0; page < MAX_PAGES; page += 1) {
    const r = await graph.post('/search/query', { requests: [{ entityTypes: ['site'], query: { queryString }, from: page * PAGE_SIZE, size: PAGE_SIZE }] });
    if (!r.ok) {
      if (page === 0) return r;
      truncated = true;
      break;
    }
    const container = firstContainer(r.value);
    addUnseenSites(container?.hits ?? [], seen, value);
    if (container?.moreResultsAvailable !== true) break;
    if (page === MAX_PAGES - 1) truncated = true;
  }
  return ok({ value, truncated });
};

// The counters of the sites the filter dropped, each present only when it is not zero.
const exclusionCounts = (filtered: {
  readonly archivedExcluded: number;
  readonly nonNavigableExcluded: number;
  readonly notFoundExcluded: number;
  readonly probeErrors: number;
  readonly probeTruncated: boolean;
}): Record<string, unknown> => ({
  ...(filtered.archivedExcluded > 0 ? { archivedExcluded: filtered.archivedExcluded } : {}),
  ...(filtered.nonNavigableExcluded > 0 ? { nonNavigableExcluded: filtered.nonNavigableExcluded } : {}),
  ...(filtered.notFoundExcluded > 0 ? { notFoundExcluded: filtered.notFoundExcluded } : {}),
  ...(filtered.probeErrors > 0 ? { archiveProbeErrors: filtered.probeErrors } : {}),
  ...(filtered.probeTruncated ? { archiveProbeTruncated: true } : {}),
});

const execute: ReadCommand['execute'] = async (graph, params) => {
  const parsed = schema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  const searched = await searchSites(graph, parsed.data.query ?? '*');
  if (!searched.ok) return searched;
  const { value, truncated } = searched.value;

  // Drop sites the user cannot open: archived (auto-archived OneDrives surface as
  // `423 resourceLocked`), non-navigable URL shapes (add-in app domains,
  // `/contentstorage/` containers, `/_layouts/` pages), and probes that 404.
  const filtered = await filterOutArchivedSites(graph, value);

  // Opt-in (`--count-files true`): one path-scoped driveItem Search query per kept site → `estimatedFileCount`.
  const missing: MissingPart[] = [];
  const sites = parsed.data.countFiles === 'true' ? await addEstimatedFileCounts(graph, filtered.value, siteWebUrl, { missing }) : filtered.value;

  // Best-effort: the index's accessible-file (driveItem) count.
  const fileEstimate = await searchIndexTotal(graph, 'driveItem', '*', missing);

  return ok({
    value: sites,
    count: sites.length,
    ...exclusionCounts(filtered),
    ...(fileEstimate !== undefined ? { fileEstimate } : {}),
    ...(truncated ? { truncated: true } : {}),
    ...missingField(missing),
  });
};

const meta: ReadCommandMeta = {
  summary:
    'Enumerate EVERY SharePoint site the signed-in user can access via the Microsoft Search index — far more than `search-sharepoint-sites-by-name`, which calls `GET /sites?search=` and returns a single capped page with no continuation. This command deep-pages the Search API (`POST /search/query` with `entityTypes: ["site"]`) using `from`/`size`, following the index\'s own `moreResultsAvailable` flag until exhausted (or the page ceiling of 60×25 = 1500 is reached, signalled by `truncated: true`), and dedupes site resources by id. The index is security-trimmed, so it returns sites you can open even when you are not a member (the gap `list-accessible-drives` cannot fill). Conversely it does NOT return OneDrives, private channel sites, or direct-link-only sites — so the *union of this command and `list-accessible-drives` is the practical maximum reachable on a delegated token* (a truly exhaustive list of every site in the tenant needs admin-only app permissions: `GET /sites/getAllSites`). Sites you cannot open are EXCLUDED so the list is not polluted with 404s: `nonNavigableExcluded` drops add-in app domains, `/contentstorage/` (SharePoint Embedded) containers, and `/_layouts/` system URLs by URL shape (no probe); each remaining site is probed (`GET /sites/{id}?$select=…,siteCollection`) and `archivedExcluded` drops archived / `423 resourceLocked` sites (e.g. an auto-archived OneDrive of a departed user) while `notFoundExcluded` drops probes that 404. Active personal OneDrives are kept. All three counters are omitted when 0. Optional `--query` narrows the index (default `*` = all accessible sites) and keeps the per-site probe cheap.',
  category: 'sharepoint',
  graphMethod: 'POST',
  graphPathTemplate: '/search/query',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/search-query',
  options: [
    {
      name: 'query',
      key: 'query',
      required: false,
      description:
        'Optional KQL filter applied to the site index (default `*` = every site you can access). Examples: a name fragment like `budget`, or `contentclass:STS_Site` to restrict to site collections. Free text is matched against site title/url.',
    },
    {
      name: 'count-files',
      key: 'countFiles',
      required: false,
      description:
        "Pass `--count-files true` to add `estimatedFileCount` to each kept site — the Microsoft Search index's security-trimmed `driveItem` total (files + folders) scoped to that site's `webUrl` via KQL `path:`. OFF by default because it issues ONE extra Search query per site (chunked, capped at 200) — a real fan-out with 429-throttling risk; narrow with `--query` first. It is an estimate, not an exact count.",
    },
  ],
  example: '{read-bin} search-all-accessible-sites --output json',
  bodyTemplate:
    "{ requests: [{ entityTypes: ['site'], query: { queryString: '{query}' }, from: <page*25>, size: 25 }] } — `{query}` defaults to `*` (all accessible sites); re-issued per page, advancing `from` by 25 until `moreResultsAvailable` is false",
  responseShape:
    '`{ value: [<Microsoft Graph site resource: { id, name, displayName?, webUrl, size?, estimatedFileCount?, … }>], count, fileEstimate?, archivedExcluded?, nonNavigableExcluded?, notFoundExcluded?, archiveProbeErrors?, truncated?: true, archiveProbeTruncated?: true, missing? }`. `estimatedFileCount` appears only with `--count-files true` — the security-trimmed `driveItem` (files+folders) estimate scoped to each site, omitted past the 200-site count cap or when the per-site query fails. `value[]` is deduped by site `id` across pages; `count` is the number of distinct sites returned (the authoritative figure). `size` (when present) is the site\'s DEFAULT document library\'s total bytes used (`drive.quota.used`, recursive) — folded onto the same per-site probe for free, omitted for sites past the probe ceiling or without a default drive; it is a data-volume signal, not a file count. `fileEstimate` (best-effort, omitted if the extra query fails) is the Microsoft Search index\'s security-trimmed `driveItem` count — roughly how many files+folders the user can access across all of SharePoint/OneDrive. `truncated: true` means paging stopped early (page ceiling hit, or a later page errored) — narrow with `--query` to see the rest; its absence means the sweep ran to completion. `archivedExcluded` (omitted when 0) counts sites dropped as archived/locked by the per-site probe; `nonNavigableExcluded` counts sites dropped by URL shape (add-in app domains, `/contentstorage/` SharePoint Embedded containers, `/_layouts/` system pages); `notFoundExcluded` counts sites whose probe returned 404. `archiveProbeErrors` (omitted when 0) counts sites whose probe failed for an unrelated reason — those are KEPT, so an archived one could slip through. `archiveProbeTruncated: true` means more sites were returned than the probe ceiling (250); the overflow is kept unprobed — narrow with `--query`. `missing[]` names each number that was refused: `{ part: "value", reason: "refused", name: "fileEstimate", error }`, and with `--count-files true` `{ part: "file-count", reason: "refused", name: <webUrl>, error }` for each refused count and `{ part: "file-count", reason: "limit", count, read }` for the rows past the cap.',
  effect: 'read',
  scopesRequired: ['Sites.Read.All'],
};

export { execute, meta, schema };
