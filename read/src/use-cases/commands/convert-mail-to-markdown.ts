import { z } from 'zod';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { simplifiedField } from '../../domain/simplified-text.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { cidImageReferences, embedInlineImages, replaceUnresolvedCidImages } from './inline-image-embedder.ts';
import type { InlineAttachment } from './inline-image-embedder.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { markQuotedHtml, markQuotedOption, markQuotedPlainText, markQuotedSchemaField, quotedModeOf, stripQuotedPlainText, stripQuotedReplies } from './mail-quote-stripper.ts';
import type { QuotedMode } from './mail-quote-stripper.ts';
import { missingField } from './missing-part.ts';
import type { MissingPart } from './missing-part.ts';
import { findPlainTextQuoteBoundary, findQuoteBoundary } from '@ask-marcel/office-core/use-cases/commands/quote-boundary.ts';
import type { Converters } from '../ports/converters.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

// `--inline-images true` opts INTO the per-image bytes-fetch + base64
// embedding. The default is text-first: an LLM that just wants the body of
// an email with several inline images was paying ~36 KB for a 6 KB body,
// mostly signature-image base64. By default no image bytes are fetched;
// every `cid:<contentId>` img degrades to a readable
// `[inline image: <name>]` placeholder and the file-attachments list still
// surfaces the inline images so the caller can fetch any of them via
// `get-mail-attachment` on demand. (Default flipped from `true` in 2.2.0.)
const schema = z.object({
  messageId: z.string().min(1),
  inlineImages: z.enum(['true', 'false']).optional(),
  keepQuoted: z.enum(['true', 'false']).optional(),
  markQuoted: markQuotedSchemaField,
});

// multi-MB attachments timeout fix. `?$expand=attachments`
// inlines every attachment's `contentBytes` (base64) into the message
// envelope. For an email with a 4 MB PDF attachment the response balloons
// past Graph's ~3 MB tolerance; Graph times out at 60s or truncates the
// JSON mid-stream. We now stage the fetch:
// 1. /me/messages/{id} (no $expand) — body + hasAttachments
// 2. /me/messages/{id}/attachments?$select (metadata only) — only if hasAttachments,
//    or if the body references a cid: image (Graph reports false for inline-only mail)
// 3. /me/messages/{id}/attachments/{a-id} (per inline image) — only for small inline images
// File attachments are listed in the markdown by name + size + id (so the
// caller can fetch them on demand via `convert-mail-attachment-to-pdf` or
// `get-mail-attachment`); their bytes never traverse this command.

const INLINE_IMAGE_SIZE_LIMIT_BYTES = 2_000_000;

// `contentId` only exists on the
// `microsoft.graph.fileAttachment` subtype, NOT on the base
// `microsoft.graph.attachment`. The `/me/messages/{id}/attachments`
// endpoint returns polymorphic entries (fileAttachment | itemAttachment |
// referenceAttachment); requesting `contentId` bare returns
// `Could not find a property named contentId on type microsoft.graph.attachment`
// and Graph fails the whole list-fetch. The CLI used to swallow this in
// a `note` field, dropping every attachment's metadata.
//
// Graph's polymorphic-cast syntax for $select on derived types is
// `microsoft.graph.<derived-type>/<field>` — the cast applies the field
// projection only to entries of that subtype, leaving other subtypes
// unaffected. Documented in Graph OData / cast operator reference.
const ATTACHMENT_METADATA_SELECT = '$select=id,name,contentType,size,isInline,microsoft.graph.fileAttachment/contentId';

// Single predicate replacing the `typeof x === 'string' && x !== ''` pattern
// that was repeated across attachment field checks. Collapses ~5 separate
// 4-mutant predicates into one place — the helper itself remains under test
// via every call site's behaviour.
const nonEmpty = (v: unknown): v is string => typeof v === 'string' && v !== '';

// Graph reports `hasAttachments: false` for a message whose only attachments
// are inline, so the flag alone hides exactly the images the body references.
// Twin of the guard in get-mail-signature.ts.
const referencesCidImage = (html: string): boolean => /\bsrc\s*=\s*["']cid:/i.test(html);

type Recipient = { readonly emailAddress?: { readonly name?: string; readonly address?: string } };

// The mail-shaped resource the pipeline renders: an Outlook `message` or a
// group `post`. A post carries no subject or recipients, and its `sender` is
// the person who wrote it while `from` is the group's address.
type MailLikeResource = {
  readonly subject?: string;
  readonly from?: Recipient;
  readonly sender?: Recipient;
  readonly toRecipients?: ReadonlyArray<Recipient>;
  readonly ccRecipients?: ReadonlyArray<Recipient>;
  readonly receivedDateTime?: string;
  readonly body?: { readonly contentType?: string; readonly content?: string };
  readonly hasAttachments?: boolean;
};

const formatAddress = (a: { readonly name?: string; readonly address?: string } | undefined): string | undefined => {
  if (!nonEmpty(a?.address)) return undefined;
  return nonEmpty(a?.name) ? `${a.name} <${a.address}>` : a.address;
};

const formatRecipients = (rs: ReadonlyArray<Recipient> | undefined): string | undefined => {
  if (!rs || rs.length === 0) return undefined;
  const parts = rs.map((r) => formatAddress(r.emailAddress)).filter(nonEmpty);
  return parts.length > 0 ? parts.join(', ') : undefined;
};

const renderHeaders = (m: MailLikeResource): string => {
  const lines: string[] = [];
  if (m.subject !== undefined) lines.push(`**Subject:** ${m.subject}`);
  const from = formatAddress(m.from?.emailAddress);
  if (from !== undefined) lines.push(`**From:** ${from}`);
  const to = formatRecipients(m.toRecipients);
  if (to !== undefined) lines.push(`**To:** ${to}`);
  const cc = formatRecipients(m.ccRecipients);
  if (cc !== undefined) lines.push(`**Cc:** ${cc}`);
  if (nonEmpty(m.receivedDateTime)) lines.push(`**Date:** ${m.receivedDateTime}`);
  return lines.join('\n');
};

// Schema validates the attachments-list Graph response at the boundary.
// Without this, a malformed shape (e.g., `{ value: "not an array" }` from a
// tenant glitch) launders through the `as` cast and throws TypeError
// downstream on `.filter()`. The schema-failure path surfaces a precise
// note in the markdown envelope instead of an unhandled exception.
//
// Regression note (v1.4.0 follow-up): every field uses `.nullish()`
// (= `.optional().nullable()`) rather than `.optional()`. Graph's
// polymorphic-cast response (`microsoft.graph.fileAttachment/contentId`)
// returns `contentId: null` on every non-fileAttachment entry — `.optional()`
// rejects `null`, which made the schema fail and the "malformed shape" note
// fire on every real call. The downstream `nonEmpty` predicate already
// treats `null` as "empty" (it requires `typeof v === 'string'`), so
// loosening the input type is safe and matches the wire reality.
const attachmentMetaSchema = z.object({
  id: z.string().nullish(),
  name: z.string().nullish(),
  contentType: z.string().nullish(),
  size: z.number().nullish(),
  isInline: z.boolean().nullish(),
  contentId: z.string().nullish(),
});

const attachmentsListSchema = z.object({
  value: z.array(attachmentMetaSchema).optional(),
});

type AttachmentMeta = z.infer<typeof attachmentMetaSchema>;

// Decimal units (1 KB = 1000 bytes, 1 MB = 1_000_000 bytes) — matches
// Outlook / Microsoft 365 user-facing size displays for email attachments.
const formatBytes = (n: number): string => {
  if (n < 1000) return `${n} B`;
  if (n < 1_000_000) return `${(n / 1000).toFixed(1)} KB`;
  return `${(n / 1_000_000).toFixed(1)} MB`;
};

// Narrowed shape produced by `isInlineImage`-filtered attachments: contentType
// and contentId are guaranteed non-empty by that predicate, so downstream code
// doesn't need defensive `?? ''` defaults. Documents the invariant in the type
// system instead of in a comment.
type InlineImageCandidate = AttachmentMeta & { readonly contentType: string; readonly contentId: string };

const isInlineImage = (a: AttachmentMeta): a is InlineImageCandidate =>
  a.isInline === true && nonEmpty(a.contentType) && a.contentType.toLowerCase().startsWith('image/') && nonEmpty(a.contentId);

type EmbedFetchResult = { readonly meta: InlineImageCandidate; readonly inline?: InlineAttachment; readonly oversize: boolean; readonly error?: GraphError };

// `resourcePath` is the message or post the image hangs off (`/me/messages/{id}`,
// `/groups/{g}/threads/{t}/posts/{p}`); its attachments live one segment below.
const fetchInlineImageBytes = async (graph: ReadGraph, resourcePath: string, meta: InlineImageCandidate): Promise<EmbedFetchResult> => {
  if ((meta.size ?? 0) > INLINE_IMAGE_SIZE_LIMIT_BYTES) return { meta, oversize: true };
  if (!nonEmpty(meta.id)) return { meta, oversize: false };
  const fetched = await graph.get(`${resourcePath}/attachments/${meta.id}`);
  if (!fetched.ok) return { meta, oversize: false, error: fetched.error };
  const body = fetched.value as { readonly contentBytes?: string };
  if (!nonEmpty(body.contentBytes)) return { meta, oversize: false };
  return {
    meta,
    oversize: false,
    inline: { contentId: meta.contentId, contentType: meta.contentType, contentBytes: body.contentBytes },
  };
};

const missingFetched = (name: string, fetched: EmbedFetchResult): MissingPart => {
  if (fetched.oversize) return { part: 'picture', reason: 'too-large', name };
  return { part: 'picture', reason: 'refused', name, ...(fetched.error === undefined ? {} : { error: fetched.error }) };
};

/**
 * The pictures that this HTML shows and that were not embedded, with the reason of each. A reference that no
 * attachment answers to, or a picture that is not marked inline, is `not-found`: there was nothing to fetch.
 */
const missingPictures = (html: string, attachments: ReadonlyArray<AttachmentMeta>, embeds: ReadonlyArray<EmbedFetchResult>): ReadonlyArray<MissingPart> =>
  cidImageReferences(html).flatMap((contentId): ReadonlyArray<MissingPart> => {
    const fetched = embeds.filter((e) => e.meta.contentId === contentId);
    if (fetched.some((e) => e.inline !== undefined)) return [];
    const attachment = attachments.find((a) => a.contentId === contentId);
    const name = nonEmpty(attachment?.name) ? attachment.name : contentId;
    if (fetched[0] !== undefined) return [missingFetched(name, fetched[0])];
    const isPicture = attachment === undefined || attachment.contentType?.toLowerCase().startsWith('image/') === true;
    return [{ part: 'picture', reason: isPicture ? 'not-found' : 'not-a-picture', name }];
  });

const renderOversizePlaceholders = (html: string, embeds: ReadonlyArray<EmbedFetchResult>): string => {
  let out = html;
  for (const e of embeds) {
    if (!e.oversize) continue;
    const label = `[inline image too large to embed: ${e.meta.name ?? 'image'} (${formatBytes(e.meta.size ?? 0)})]`;
    out = out.replaceAll(`cid:${e.meta.contentId}`, label);
  }
  return out;
};

// `includeInlineImages` is set when CMtM is in `--inline-images false` mode:
// the body keeps raw `cid:<contentId>` refs (no data-URI embedding), so the
// caller would lose visibility of inline images entirely if the attachment
// list still filtered them out. Surface them alongside regular file
// attachments so the LLM can decide whether to fetch the bytes separately.
const renderFileAttachmentsList = (attachments: ReadonlyArray<AttachmentMeta>, includeInlineImages: boolean, fetchHint: string): string => {
  const fileAttachments = attachments.filter((a) => (includeInlineImages || !isInlineImage(a)) && nonEmpty(a.name));
  if (fileAttachments.length === 0) return '';
  const items = fileAttachments.map((a) => {
    const size = typeof a.size === 'number' ? ` (${formatBytes(a.size)}` : '';
    const type = nonEmpty(a.contentType) ? `, ${a.contentType}` : '';
    const id = nonEmpty(a.id) ? `, id: ${a.id}` : '';
    return `- ${a.name ?? ''}${size}${type}${id})`;
  });
  return ['**Attachments:**', ...items, fetchHint].join('\n');
};

// Tags out. Split on `<` rather than matched with `<[^>]+>`: that pattern
// backtracks super-linearly on an unterminated `<` (sonarjs/slow-regex), and
// bounding the quantifier is not an option because one inline image's base64
// `src` makes a single tag megabytes long. Text before the first `<` is kept
// whole, and an unterminated tag keeps its text rather than swallowing the rest
// of the body.
const withoutTags = (body: string): string => {
  const [leadingText, ...afterTagOpen] = body.split('<');
  return [leadingText, ...afterTagOpen.map((part) => part.slice(part.indexOf('>') + 1))].join(' ');
};

// Visible-text length: tags out, entity and whitespace runs normalized. An
// Outlook quote is mostly style attributes, so raw HTML length reports a body as
// largely intact when nearly all of its readable text has gone.
const visibleLength = (body: string): number => withoutTags(body).replaceAll('&nbsp;', ' ').replaceAll(/\s+/g, ' ').trim().length;

// How much of the body the strip took, as a percentage of its readable text.
// The note used to fire identically whether one line or a hundred went, so a
// caller had no way to tell a correct strip from a body a heuristic had
// destroyed except by refetching with --keep-quoted (reported 2026-08-30).
const removedSharePercent = (body: string, boundary: number): number => {
  const total = visibleLength(body);
  // A body that is nothing but the marker has no readable text at all. All of
  // it is quote, so the honest answer is 100 rather than a division by zero.
  if (total === 0) return 100;
  return Math.round(((total - visibleLength(body.slice(0, boundary))) / total) * 100);
};

type MarkdownRenderOptions = {
  readonly inlineImages: boolean;
  readonly quoted: QuotedMode;
  /** Closing line of the attachments list, naming the command that fetches their bytes. */
  readonly attachmentHint: string;
  readonly renderHeaders: (m: MailLikeResource) => string;
};

type AttachmentsRead = { readonly attachments: ReadonlyArray<AttachmentMeta>; readonly note: string | undefined; readonly missing: ReadonlyArray<MissingPart> };

// The attachments of the message, with a note when they could not be listed.
// None, without a call, when the message has none and its body names no cid: image.
const listAttachments = async (graph: ReadGraph, resourcePath: string, mayHaveAttachments: boolean): Promise<AttachmentsRead> => {
  if (!mayHaveAttachments) return { attachments: [], note: undefined, missing: [] };
  const listed = await graph.get(`${resourcePath}/attachments?${ATTACHMENT_METADATA_SELECT}`);
  if (!listed.ok) {
    const note = `attachments-list fetch failed (${listed.error.type}: ${listed.error.message}) — markdown body returned without attachment metadata`;
    return { attachments: [], note, missing: [{ part: 'attachments', reason: 'refused', error: listed.error }] };
  }
  const parsed = attachmentsListSchema.safeParse(listed.value);
  if (parsed.success) return { attachments: parsed.data.value ?? [], note: undefined, missing: [] };
  return {
    attachments: [],
    missing: [{ part: 'attachments', reason: 'refused' }],
    note: `attachments-list returned a malformed shape (${formatZodError(parsed.error)}) — markdown body returned without attachment metadata`,
  };
};

const labelsByContentId = (attachments: ReadonlyArray<AttachmentMeta>): ReadonlyMap<string, string> => {
  const labels = new Map<string, string>();
  for (const a of attachments) {
    if (nonEmpty(a.contentId) && nonEmpty(a.name)) labels.set(a.contentId, a.name);
  }
  return labels;
};

type RenderedBody = { readonly bodyMd: string; readonly quotedStripped: boolean; readonly quotedBoundary: number; readonly simplified?: { readonly simplified?: true } };

// The removed share is measured from the boundary, never from the stripped
// output: that output carries the strip marker, whose own text would make a
// short body look like it had GROWN. Locating the boundary a second time is a
// regex scan over a string already in memory, cheaper than widening the
// strippers' return type for this one caller.
// `--mark-quoted true`: the full body with the line where the quoted part
// starts. Nothing is stripped, so there is no removed share to report.
const renderMarkedBody = (converters: Converters, isHtml: boolean, inlined: string): Result<RenderedBody, GraphError> => {
  const marked = isHtml ? markQuotedHtml(inlined, converters.htmlToMarkdown) : ok(markQuotedPlainText(inlined));
  if (!marked.ok) return marked;
  return ok({ bodyMd: marked.value, quotedStripped: false, quotedBoundary: -1, ...(isHtml ? { simplified: simplifiedField(marked.value) } : {}) });
};

const renderBody = (converters: Converters, isHtml: boolean, inlined: string, quoted: QuotedMode): Result<RenderedBody, GraphError> => {
  if (quoted === 'mark') return renderMarkedBody(converters, isHtml, inlined);
  const keepQuoted = quoted === 'keep';
  if (isHtml) {
    // Strip quoted reply chains before turndown (the Outlook / Gmail markers
    // are still HTML at this point). v1 covers HTML bodies only — plain-text
    // reply detection is a separate heuristic.
    const stripped = keepQuoted ? { html: inlined, stripped: false } : stripQuotedReplies(inlined);
    const converted = converters.htmlToMarkdown(stripped.html);
    if (!converted.ok) return converted;
    return ok({ bodyMd: converted.value, quotedStripped: stripped.stripped, quotedBoundary: findQuoteBoundary(inlined), simplified: simplifiedField(converted.value) });
  }
  // Plain-text body: strip the quoted reply chain with the line-anchored
  // plain-text markers (Original Message / "On … wrote:" / leading `>`).
  const stripped = keepQuoted ? { text: inlined, stripped: false } : stripQuotedPlainText(inlined);
  return ok({ bodyMd: stripped.text, quotedStripped: stripped.stripped, quotedBoundary: findPlainTextQuoteBoundary(inlined) });
};

// When inline-image embedding is disabled, skip the per-image bytes
// fetch AND the oversize-placeholder pass — the body keeps its raw
// `cid:<contentId>` references, and the file-attachments list (rendered
// below) still surfaces the inline images by name + id so the caller
// knows they exist. The caller passes no attachments then.
const embedImages = async (
  graph: ReadGraph,
  resourcePath: string,
  rawHtml: string,
  attachments: ReadonlyArray<AttachmentMeta>
): Promise<{ readonly html: string; readonly embeds: ReadonlyArray<EmbedFetchResult> }> => {
  const embedResults = await Promise.all(attachments.filter(isInlineImage).map((meta) => fetchInlineImageBytes(graph, resourcePath, meta)));
  const inlineImages = embedResults.flatMap((r) => (r.inline ? [r.inline] : []));
  const withPlaceholders = renderOversizePlaceholders(rawHtml, embedResults);
  return { html: inlineImages.length > 0 ? embedInlineImages(withPlaceholders, inlineImages) : withPlaceholders, embeds: embedResults };
};

// The part of the body that the answer shows: without the quoted chain when that was left out.
const shownPart = (rawHtml: string, isHtml: boolean, quotedStripped: boolean): string => {
  if (!quotedStripped) return rawHtml;
  return rawHtml.slice(0, isHtml ? findQuoteBoundary(rawHtml) : findPlainTextQuoteBoundary(rawHtml));
};

// With no list of the attachments nothing is known about a picture, and the list itself is what is missing.
const missingParts = (listed: AttachmentsRead, picturesAsked: boolean, shownHtml: string, embeds: ReadonlyArray<EmbedFetchResult>): ReadonlyArray<MissingPart> =>
  picturesAsked && listed.missing.length === 0 ? missingPictures(shownHtml, listed.attachments, embeds) : listed.missing;

// The envelope's note: the attachments-list failure, and the share of the body a strip removed.
const envelopeNote = (attachmentsListNote: string | undefined, strippedPercent: number | undefined): string | undefined => {
  const notes: string[] = [];
  if (attachmentsListNote !== undefined) notes.push(attachmentsListNote);
  if (strippedPercent !== undefined) notes.push(`quoted reply chain stripped (removed ${strippedPercent}% of the body text) — pass --keep-quoted true to include it`);
  return notes.length > 0 ? notes.join('; ') : undefined;
};

// The pipeline behind `convert-mail-to-markdown` and
// `convert-group-post-to-markdown`. `resourcePath` is the message or post
// (`/me/messages/{id}`, `/groups/{g}/threads/{t}/posts/{p}`) and its attachments
// always live one segment below it, so the only things that differ between the
// two are the header line-up and the fetch hint, which arrive as options.
const renderMessageAsMarkdown = async (converters: Converters, graph: ReadGraph, resourcePath: string, options: MarkdownRenderOptions): Promise<Result<unknown, GraphError>> => {
  const { inlineImages: embedInlineImagesEnabled, quoted } = options;

  const fetched = await graph.get(resourcePath);
  if (!fetched.ok) return fetched;

  const m = fetched.value as MailLikeResource;

  const rawHtml = m.body?.content ?? '';
  const listed = await listAttachments(graph, resourcePath, m.hasAttachments === true || referencesCidImage(rawHtml));
  const { attachments } = listed;

  const { html: embedded, embeds } = await embedImages(graph, resourcePath, rawHtml, embedInlineImagesEnabled ? attachments : []);
  const headers = options.renderHeaders(m);
  // Whatever the embed pass left as a raw cid: reference (embedding
  // disabled, an individual fetch failure, a non-image inline attachment, a
  // cid with no matching attachment) becomes a readable placeholder so the
  // markdown never carries a broken cid: link.
  const inlined = replaceUnresolvedCidImages(embedded, labelsByContentId(attachments));
  const isHtml = m.body?.contentType === 'html';
  const body = renderBody(converters, isHtml, inlined, quoted);
  if (!body.ok) return body;
  const { bodyMd, quotedStripped, quotedBoundary } = body.value;
  const missing = missingParts(listed, embedInlineImagesEnabled, shownPart(rawHtml, isHtml, quotedStripped), embeds);
  const fileList = renderFileAttachmentsList(attachments, !embedInlineImagesEnabled, options.attachmentHint);
  const text = [headers, bodyMd, fileList].filter((s) => s !== '').join('\n\n');

  // size = UTF-8 byte count; `text.length` is UTF-16 code units.
  const envelope = {
    contentType: 'text/markdown',
    size: new TextEncoder().encode(text).byteLength,
    text,
    ...body.value.simplified,
    ...missingField(missing),
  };
  const note = envelopeNote(listed.note, quotedStripped ? removedSharePercent(inlined, quotedBoundary) : undefined);
  return ok(note === undefined ? envelope : { ...envelope, note });
};

const MAIL_ATTACHMENT_HINT = '_Use `convert-mail-attachment-to-pdf` or `get-mail-attachment` with the attachment id to fetch._';

const createExecute =
  (converters: Converters): ReadCommand['execute'] =>
  async (graph: ReadGraph, params: Record<string, string>): Promise<Result<unknown, GraphError>> => {
    const parsed = schema.safeParse(params);
    if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
    const quoted = quotedModeOf(parsed.data.keepQuoted, parsed.data.markQuoted);
    if (!quoted.ok) return quoted;
    return renderMessageAsMarkdown(converters, graph, `/me/messages/${parsed.data.messageId}`, {
      // Embedding is opt-in (`--inline-images true`): the default skips the
      // per-image bytes fetch entirely and renders placeholders instead, which
      // is what an LLM consumer wants from a text command.
      inlineImages: parsed.data.inlineImages === 'true',
      // Quoted reply chains / forwarded-message blocks are stripped by default
      // (they duplicate content already in earlier messages and blow the context
      // budget). Pass `--keep-quoted true` to preserve the full body, and
      // `--mark-quoted true` with it to mark where the quoted part starts.
      quoted: quoted.value,
      attachmentHint: MAIL_ATTACHMENT_HINT,
      renderHeaders,
    });
  };

const meta: ReadCommandMeta = {
  summary:
    'Render a single Outlook email as markdown — headers (`**Subject:**`, `**From:**`, `**To:**`, `**Cc:**` only when present, `**Date:**`), followed by the body run through turndown. By default NO image bytes are fetched: every inline `cid:` image renders as a readable `[inline image: <name>]` placeholder and the images surface in the file-attachments list, so the output stays close to the text size (an email whose 6 KB body carried 30 KB of signature-image base64 now ships at ~6 KB). Pass `--inline-images true` to embed inline images (`isInline:true` + `image/*` content-type, size ≤ 2 MB) as base64 `data:` URIs for self-contained output (non-image inline attachments are never embedded; oversize inline images keep a placeholder note; a cid whose per-image fetch fails degrades to the placeholder too). File attachments are always listed below the body by name + size + id; their bytes are NOT fetched here — call `convert-mail-attachment-to-pdf` or `get-mail-attachment` with the id when you actually need them. Staged-fetch design: one call for the body, one for the attachments-metadata list (when `hasAttachments` is true or the body references a `cid:` image, since Graph reports false for inline-only mail), and with `--inline-images true` one per small inline image — replaces the old `?$expand=attachments` which timed out / truncated on messages with multi-MB attachments.',
  category: 'mail',
  graphMethod: 'GET',
  graphPathTemplate: '/me/messages/{message-id}',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/message-get',
  options: [
    {
      name: 'message-id',
      key: 'messageId',
      required: true,
      description: 'Outlook message ID. Returned by `list-mail-messages` or `list-mail-folder-messages`.',
    },
    {
      name: 'inline-images',
      key: 'inlineImages',
      required: false,
      description:
        'Pass `--inline-images true` to fetch small inline images (≤ 2 MB, `image/*` only) and embed them as base64 `data:` URIs. Default is `false` (text-first): no per-image bytes fetch, and every inline `cid:` image renders as a `[inline image: <name>]` placeholder while still appearing in the file-attachments list, so the LLM caller sees what exists and can fetch any specific image via `get-mail-attachment` on demand. Embedding a 6-inline-image email inflated a 6 KB body to ~36 KB; the default keeps it near 6 KB.',
    },
    {
      name: 'keep-quoted',
      key: 'keepQuoted',
      required: false,
      description:
        'Quoted reply chains and forwarded-message blocks are stripped by default (they duplicate content already present in earlier messages and inflate the context budget). The stripped tail is replaced with a single visible marker naming this flag, so nothing is removed silently. Pass `--keep-quoted true` to preserve the full body. Only well-known structural markers are cut: in HTML bodies Outlook `divRplyFwdMsg` / `appendonsend` / `stopSpelling`, Gmail `gmail_quote`, the Outlook reply border separator (`#E1E1E1` on desktop, `#B5C4DF` on Mac/mobile, in either the hex or the `border-color:rgb(\u2026)` longhand new Outlook writes), the new-Outlook `mail-editor-reference-message-container` but only when a header block opens inside it (the same id also wraps a body that quotes nothing, so the id alone never cuts), and a bold `From:`/`Sent:` header-label pair (localized variants recognized: 发件人/发送时间, De/Envoyé, Von/Gesendet, Da/Inviato, De/Enviado, Van/Verzonden, 差出人/送信日時, 보낸 사람/보낸 날짜 — a lone bolded "From:" without its companion label never cuts); in plain-text bodies the `Original Message` banner, the `On … wrote:` attribution line, leading `>` quote lines, and the same localized `From:`+`Sent:` line pairs. When a chain is stripped the `note` reports what share of the body\u2019s readable text went with it (`removed 62% of the body text`), so a caller can tell a normal strip from one that swallowed the message without refetching to compare.',
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
    markQuotedOption,
  ],
  example: "{read-bin} convert-mail-to-markdown --message-id 'AAMkAD...'",
  responseShape:
    '`{ contentType: "text/markdown", size, text, simplified?, note?, missing? }` — headers + turndown-rendered body + (when present) a file-attachments list. `simplified: true` says that the HTML was too large or too deeply nested for markdown, or could not be converted: the text is then its plain text, without links and pictures, and a note above it says so. The optional `note` carries a partial-success hint when the attachments-metadata fetch fails after the body succeeded, and/or a flag that a quoted reply chain was stripped, carrying the share of the body\u2019s readable text that went with it (`quoted reply chain stripped (removed 62% of the body text) \u2014 pass --keep-quoted true to include it`). A share near 100% on a message that should have had a real reply above the quote is the signature of a mis-detected boundary: refetch with `--keep-quoted true` to confirm. A refused read of the attachments is also in `missing[]`, as `{ part: "attachments", reason: "refused", error }`. With `--inline-images true` each picture that the text shows and the answer does not hold is there too, as `{ part: "picture", reason, name, error? }`: `reason` is `refused`, `too-large` (over 2 MB), `not-a-picture`, or `not-found` when no inline picture of the message answers to the reference.',
  producesBytes: true,
  effect: 'read',
  scopesRequired: ['Mail.Read'],
};

// Shared with get-mail-signature, which fetches the same inline images by the
// same rules, and with convert-group-post-to-markdown, which runs the whole
// pipeline on a group post. Cross-command import precedent: read-mail-attachment.ts.
export {
  ATTACHMENT_METADATA_SELECT,
  attachmentsListSchema,
  createExecute,
  fetchInlineImageBytes,
  formatAddress,
  formatBytes,
  isInlineImage,
  meta,
  missingPictures,
  nonEmpty,
  renderMessageAsMarkdown,
  schema,
};
export type { AttachmentMeta, InlineImageCandidate, MailLikeResource, MarkdownRenderOptions };
