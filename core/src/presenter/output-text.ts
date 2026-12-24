import type { NameSource } from '../domain/bin-names.ts';
import { fillNamesOrKeep } from '../domain/bin-names.ts';
import { canonicalizeGraphCursor } from './graph-cursor.ts';
import { splitMissing } from './missing-text.ts';
import { withoutLineBreaks } from './one-line.ts';

type Cursors = {
  readonly nextLink?: string;
  readonly deltaLink?: string;
  readonly count?: number;
};

const HOIST_KEYS: ReadonlySet<string> = new Set(['@odata.nextLink', '@odata.deltaLink', '@odata.count']);

const isRecord = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value);

const isTextPayload = (record: Record<string, unknown>): boolean =>
  typeof record.contentType === 'string' && record.contentType.startsWith('text/') && typeof record.text === 'string';

const isBinaryPayload = (record: Record<string, unknown>): boolean =>
  typeof record.contentType === 'string' && typeof record.size === 'number' && typeof record.base64 === 'string';

// A media envelope whose images still carry base64 (not yet written by
// --output-dir). Text output replaces the base64 blobs with a one-line hint
// so stdout stays small; JSON output keeps them.
const isUnsavedMediaPayload = (record: Record<string, unknown>): boolean =>
  Array.isArray(record.media) && record.media.length > 0 && record.media.every((m) => isRecord(m) && typeof m.base64 === 'string');

const mediaHintLine = (media: ReadonlyArray<unknown>): string => {
  const totalBytes = media.reduce((sum: number, m) => sum + (isRecord(m) && typeof m.sizeBytes === 'number' ? m.sizeBytes : 0), 0);
  return `${media.length} image(s), ${Math.round(totalBytes / 1024)} KB total — use --output-dir <dir> to extract them to disk (base64 omitted from text output; add --output json to inline it)\n`;
};

const encodeScalar = (value: unknown): string => {
  if (value === null) return 'null';
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return String(value);
  return JSON.stringify(value);
};

const inlineArray = (arr: ReadonlyArray<unknown>): string => `[${arr.map(encodeScalar).join(', ')}]`;

// Loop-push instead of `target.push(...lines)`: a spread passes every element
// as a call argument on the stack, and JavaScriptCore throws `Maximum call
// stack size exceeded` above a stack-depth-dependent argument count (~400K
// under the real CLI stack on Bun 1.3.x). A 3,589-item search-all-files
// response rendered to enough lines to cross it, so text mode crashed with
// exit 1 while JSON mode worked. Payload size must never be the renderer's
// problem; loop-append has no argument-count ceiling.
const appendLines = (target: string[], lines: ReadonlyArray<string>): void => {
  for (const line of lines) target.push(line);
};

const renderArrayField = (key: string, arr: ReadonlyArray<unknown>, indent: string): ReadonlyArray<string> => {
  if (arr.length === 0) return [`${indent}${key}: []`];
  if (arr.every((v) => !isRecord(v))) return [`${indent}${key}: ${inlineArray(arr)}`];
  const childIndent = `${indent}  `;
  const blocks: string[] = [`${indent}${key}:`];
  arr.forEach((item, idx) => {
    if (idx > 0) blocks.push('');
    appendLines(blocks, renderRecordLines(item as Record<string, unknown>, childIndent));
  });
  return blocks;
};

const renderRecordLines = (record: Record<string, unknown>, indent: string): ReadonlyArray<string> => {
  const lines: string[] = [];
  for (const [key, value] of Object.entries(record)) {
    if (value === undefined) continue;
    if (isRecord(value)) {
      lines.push(`${indent}${key}:`);
      appendLines(lines, renderRecordLines(value, `${indent}  `));
    } else if (Array.isArray(value)) {
      appendLines(lines, renderArrayField(key, value, indent));
    } else {
      lines.push(`${indent}${key}: ${encodeScalar(value)}`);
    }
  }
  return lines;
};

const extractCursors = (record: Record<string, unknown>): { readonly stripped: Record<string, unknown>; readonly cursors: Cursors } => {
  const stripped: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(record)) if (!HOIST_KEYS.has(key)) stripped[key] = value;
  const nextLink = record['@odata.nextLink'];
  const deltaLink = record['@odata.deltaLink'];
  const count = record['@odata.count'];
  return {
    stripped,
    cursors: {
      ...(typeof nextLink === 'string' ? { nextLink: canonicalizeGraphCursor(nextLink) } : {}),
      ...(typeof deltaLink === 'string' ? { deltaLink: canonicalizeGraphCursor(deltaLink) } : {}),
      ...(typeof count === 'number' ? { count } : {}),
    },
  };
};

// Render a cursor as a ready-to-run command instead of a bare URL, so both a
// human and an LLM can copy the whole line and paste it — no need to remember
// the `next-page --url` incantation. The URL is SINGLE-quoted: it carries `$`
// (in `$top`/`$skip`/`$skiptoken`) and `&`, both of which a shell would
// otherwise expand/background under double quotes or no quotes. Pagination
// cursors are skiptoken/skip/deltatoken URLs that never contain a `'`, so
// single-quoting is safe without escaping. Both nextLink and deltaLink resume
// through the same `next-page` command.
//
// `tenantId` is appended when the originating call carried `--tenant-id`. A
// partner-tenant cursor is signed with a guest token for that tenant, and the
// `@odata.nextLink` Graph returns carries no tenant at all, so a footer without
// the flag re-signs page 2 with the home token and dies at `401
// invalidAudienceUri`. Copy-pasteable is the whole point of this line; a line
// that 401s is worse than no line.
//
// `nextPage` is `next-page` behind the bin of the package that holds it, filled
// once per render (bin-names.ts).
type Follow = { readonly nextPage: string; readonly tenantId?: string };

const asFollowCommand = (url: string, follow: Follow): string => {
  const tenantFlag = follow.tenantId === undefined ? '' : ` --tenant-id ${follow.tenantId}`;
  return `${follow.nextPage} --url '${url}'${tenantFlag}`;
};

const renderFooter = (cursors: Cursors, follow: Follow, extraParts: ReadonlyArray<string> = []): string => {
  const parts: string[] = [];
  if (cursors.nextLink !== undefined) parts.push(`next: ${asFollowCommand(cursors.nextLink, follow)}`);
  if (cursors.deltaLink !== undefined) parts.push(`delta: ${asFollowCommand(cursors.deltaLink, follow)}`);
  if (cursors.count !== undefined) parts.push(`count: ${cursors.count}`);
  appendLines(parts, extraParts);
  return parts.length === 0 ? '' : `--- ${parts.join(' · ')}`;
};

const appendFooter = (body: string, footer: string): string => (footer === '' ? `${body}\n` : `${body}\n\n${footer}\n`);

const renderCollection = (items: ReadonlyArray<unknown>, footer: string): string => {
  if (items.length === 0) return appendFooter('(no items)', footer);
  const blocks = items.map((item) => (isRecord(item) ? renderRecordLines(item, '').join('\n') : encodeScalar(item)));
  return appendFooter(blocks.join('\n\n'), footer);
};

const isScalar = (value: unknown): boolean => value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean';

const renderEnveloped = (data: Record<string, unknown>, follow: Follow): string => {
  if (isTextPayload(data)) {
    // The markdown commands park what a reader must know about the render
    // (a cut walk, omitted events, a failed sub-read) in `note`; the JSON
    // envelope carries it as a field, so the text form prints it as a footer
    // the way `next:` is printed, instead of dropping it.
    const note = typeof data.note === 'string' && data.note !== '' ? `\n\nnote: ${data.note}` : '';
    return `${data.text as string}${note}\n`;
  }
  if (isBinaryPayload(data)) return `binary: ${data.contentType as string}, ${data.size as number} bytes — use --output-path to save\n`;
  if (isUnsavedMediaPayload(data)) {
    // A media answer's note (the files a forwarded mail held that were skipped) is kept too.
    const note = typeof data.note === 'string' && data.note !== '' ? `note: ${data.note}\n` : '';
    return `${mediaHintLine(data.media as ReadonlyArray<unknown>)}${note}`;
  }
  const { stripped, cursors } = extractCursors(data);
  // A `value: []` envelope whose only other keys are scalars (`count`,
  // `truncated`, …) is a collection: render the items as top-level blocks and
  // hoist the scalar siblings into the footer next to the cursors. Rendering
  // such envelopes through the record path nested every item under a
  // `value:` tree, unreadable for the 3,000-item aggregated-search shapes.
  if (Array.isArray(stripped.value)) {
    const siblings = Object.entries(stripped).filter(([key, value]) => key !== 'value' && value !== undefined);
    if (siblings.every(([, value]) => isScalar(value))) {
      const siblingParts = siblings.map(([key, value]) => `${key}: ${withoutLineBreaks(encodeScalar(value))}`);
      return renderCollection(stripped.value, renderFooter(cursors, follow, siblingParts));
    }
  }
  return appendFooter(renderRecordLines(stripped, '').join('\n'), renderFooter(cursors, follow));
};

// `names`: the package whose bins the footer names; without it the footer keeps the placeholder.
const renderTextOutput = (data: unknown, tenantId?: string, names?: NameSource): string => {
  if (isRecord(data)) {
    const { rest, lines } = splitMissing(data);
    // The note can hold a file name or an error text from outside, in every shape of answer.
    const told = typeof rest.note === 'string' ? { ...rest, note: withoutLineBreaks(rest.note) } : rest;
    return `${renderEnveloped(told, { nextPage: fillNamesOrKeep('{read-bin} next-page', names), ...(tenantId === undefined ? {} : { tenantId }) })}${lines}`;
  }
  if (Array.isArray(data)) return `${data.map((v) => (isRecord(v) ? renderRecordLines(v, '').join('\n') : encodeScalar(v))).join('\n')}\n`;
  return `${encodeScalar(data)}\n`;
};

export { renderTextOutput };
