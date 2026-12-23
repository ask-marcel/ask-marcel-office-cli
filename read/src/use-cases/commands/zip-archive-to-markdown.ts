import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Converters, ZipEntry } from '../ports/converters.ts';
import { extractImagesFromBytes } from './image-extraction.ts';
import type { MediaEnvelope } from './media-files.ts';
import { missingField } from './missing-part.ts';
import type { MissingPart } from './missing-part.ts';
import { bytesToMarkdown, NESTED_HINTS } from './markdown-dispatch.ts';

/**
 * Shared "unzip + convert every contained file" core behind
 * `convert-drive-item-zip-to-markdown` (a OneDrive / SharePoint .zip),
 * `convert-mail-attachment-zip-to-markdown` (an Outlook .zip attachment), and
 * `convert-local-file-to-markdown` (a .zip on disk). Each entry is run through the same
 * `bytesToMarkdown` dispatch the markdown commands use; an entry the dispatch
 * can't convert (image, binary, nested archive, scanned PDF) is LISTED with a
 * note instead of failing the whole archive. Notes use the container-neutral
 * NESTED_HINTS: entries live INSIDE the zip, so caller-specific
 * sibling-command pointers (`extract-drive-item-images`, …) cannot reach them.
 */

// Bound the fan-out: the whole archive is buffered in memory and converted
// entry-by-entry, so a pathological archive can't run unbounded.
const MAX_ENTRIES = 100;

type FileResult = {
  readonly path: string;
  readonly contentType?: string;
  readonly size?: number;
  readonly text?: string;
  readonly note?: string;
  readonly images?: MediaEnvelope['media'];
};
type ZipArchiveResult = {
  readonly count: number;
  readonly truncated?: true;
  readonly totalEntries?: number;
  readonly files: ReadonlyArray<FileResult>;
  readonly missing?: ReadonlyArray<MissingPart>;
};

type EntryImages = { readonly media: MediaEnvelope['media']; readonly missing: ReadonlyArray<MissingPart> };

// Embedded images of one entry, best-effort: an entry type that carries none
// (or isn't a supported document) simply yields [], and a document whose images
// cannot be read out is named as missing them. The fetchHint is empty —
// these images travel back inline; there is no per-entry sibling command.
const entryImages = async (converters: Converters, entry: ZipEntry): Promise<EntryImages> => {
  const r = await extractImagesFromBytes(converters, entry.bytes, entry.path, '');
  if (r.ok) return { media: r.value.media, missing: [] };
  const canHoldImages = r.error.type !== 'api_error' || r.error.code !== 'unsupported_document';
  return { media: [], missing: canHoldImages ? [{ part: 'picture', reason: 'unreadable', name: entry.path, error: r.error }] : [] };
};

// An options object rather than a positional-boolean tail: the flags each zip
// command forwards to the per-entry dispatch only grow (a `.msg` entry now honours
// `--keep-quoted` too), and `f(bytes, true, false, true)` is unreadable.
type ZipArchiveOptions = { readonly includeMetadata: boolean; readonly includeImages?: boolean; readonly keepQuoted?: boolean; readonly maxCells?: number };

type ConvertedEntry = { readonly file: FileResult; readonly missing: ReadonlyArray<MissingPart> };

const convertEntry = async (converters: Converters, entry: ZipEntry, opts: ZipArchiveOptions): Promise<ConvertedEntry> => {
  const r = await bytesToMarkdown(
    converters,
    entry.bytes,
    entry.path,
    { includeMetadata: opts.includeMetadata, keepQuoted: opts.keepQuoted, maxCells: opts.maxCells },
    NESTED_HINTS
  );
  if (!r.ok) return { file: { path: entry.path, note: r.error.message }, missing: [{ part: 'file', reason: 'not-converted', name: entry.path, error: r.error }] };
  const env = r.value as { contentType: string; size: number; text: string };
  const base = { path: entry.path, contentType: env.contentType, size: env.size, text: env.text };
  if (opts.includeImages !== true) return { file: base, missing: [] };
  const { media, missing } = await entryImages(converters, entry);
  return { file: media.length > 0 ? { ...base, images: media } : base, missing };
};

const convertZipArchive = async (converters: Converters, bytes: Uint8Array, opts: ZipArchiveOptions): Promise<Result<ZipArchiveResult, GraphError>> => {
  const entries = await converters.openZipEntries(bytes);
  if (!entries.ok) return entries;
  const capped = entries.value.slice(0, MAX_ENTRIES);
  const converted = await Promise.all(capped.map((entry) => convertEntry(converters, entry, opts)));
  const files = converted.map((c) => c.file);
  const missing = converted.flatMap((c) => c.missing);
  if (entries.value.length > MAX_ENTRIES) {
    const pastTheCap: MissingPart = { part: 'file', reason: 'limit', count: entries.value.length - MAX_ENTRIES, read: MAX_ENTRIES };
    return ok({ count: files.length, totalEntries: entries.value.length, truncated: true, files, ...missingField([...missing, pastTheCap]) });
  }
  return ok({ count: files.length, files, ...missingField(missing) });
};

export { convertZipArchive, MAX_ENTRIES };
export type { FileResult, ZipArchiveOptions, ZipArchiveResult };
