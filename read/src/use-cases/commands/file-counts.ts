import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { MissingPart } from './missing-part.ts';
import { searchIndexTotal } from './search-index-total.ts';

/**
 * Opt-in per-entry file count: scope the Microsoft Search `driveItem` index to
 * ONE site/drive by its webUrl (KQL `path:`) and read the security-trimmed
 * `total` (files + folders). One Search query per entry, so this is behind a
 * flag and the fan-out is chunked + capped. Double-quotes in the URL are
 * stripped before interpolation so they cannot break out of the KQL phrase.
 */

const FILE_COUNT_CHUNK = 10;
const FILE_COUNT_MAX = 200;

type FileCount = { readonly count: number | undefined; readonly missing: ReadonlyArray<MissingPart> };

const NOT_COUNTED: FileCount = { count: undefined, missing: [] };

const countForUrl = async (graph: ReadGraph, webUrl: string): Promise<FileCount> => {
  if (webUrl === '') return NOT_COUNTED;
  const missing: MissingPart[] = [];
  const count = await searchIndexTotal(graph, 'driveItem', `path:"${webUrl.replaceAll('"', '')}"`, missing);
  return { count, missing: missing.map((part) => ({ ...part, part: 'file-count', name: webUrl })) };
};

const countsForUrls = async (graph: ReadGraph, urls: ReadonlyArray<string>, max: number, chunk: number): Promise<ReadonlyArray<FileCount>> => {
  const out: FileCount[] = [];
  for (let start = 0; start < urls.length; start += chunk) {
    const slice = urls.slice(start, start + chunk);
    const done = await Promise.all(slice.map((url, j) => (start + j < max ? countForUrl(graph, url) : Promise.resolve(NOT_COUNTED))));
    out.push(...done);
  }
  return out;
};

type FileCountOptions = { readonly max?: number; readonly chunk?: number; readonly missing?: MissingPart[] };

// Return a copy of `entries` with `estimatedFileCount` merged onto each object
// entry whose webUrl yields a count; entries past the cap or without a webUrl
// are returned unchanged. Each count that was refused, and the number of entries
// past the cap, are added to `options.missing`.
const addEstimatedFileCounts = async (
  graph: ReadGraph,
  entries: ReadonlyArray<unknown>,
  webUrlOf: (entry: unknown) => string | undefined,
  options?: FileCountOptions
): Promise<ReadonlyArray<unknown>> => {
  const max = options?.max ?? FILE_COUNT_MAX;
  const chunk = options?.chunk ?? FILE_COUNT_CHUNK;
  const counts = await countsForUrls(
    graph,
    entries.map((e) => webUrlOf(e) ?? ''),
    max,
    chunk
  );
  const pastTheCap = Math.max(0, entries.length - max);
  options?.missing?.push(...counts.flatMap((c) => c.missing));
  if (pastTheCap > 0) options?.missing?.push({ part: 'file-count', reason: 'limit', count: pastTheCap, read: max });
  return entries.map((entry, i) => {
    const count = counts[i]?.count;
    return count !== undefined && entry !== null && typeof entry === 'object' ? { ...entry, estimatedFileCount: count } : entry;
  });
};

export { addEstimatedFileCounts };
