import { z } from 'zod';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { convertFetchedAttachment, MAIL_HINTS } from './convert-mail-attachment-to-markdown.ts';
import { base64ToBytes } from '@ask-marcel/office-core/use-cases/commands/fetch-raw-bytes.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { keepQuotedOption, keepQuotedSchemaField } from './mail-quote-stripper.ts';
import { MAX_CELLS_OPTION, maxCellsField, refuseSheet, SHEET_OPTION } from './xlsx-to-markdown.ts';
import { convertZipArchive } from './zip-archive-to-markdown.ts';
import type { Converters } from '../ports/converters.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

const schema = z.object({
  messageId: z.string().min(1),
  attachmentId: z.string().min(1),
  includeMetadata: z.enum(['true', 'false']).optional(),
  keepQuoted: keepQuotedSchemaField,
  sheet: z.string().min(1).optional(),
  maxCells: maxCellsField,
});

// A fileAttachment whose bytes are a zip archive — by extension or content-type.
// (`x-zip-compressed` is the legacy Windows/Outlook content-type for .zip.)
const isZipAttachment = (a: Record<string, unknown>): boolean => {
  if (a['@odata.type'] !== '#microsoft.graph.fileAttachment') return false;
  const name = typeof a['name'] === 'string' ? a['name'].toLowerCase() : '';
  const contentType = typeof a['contentType'] === 'string' ? a['contentType'].toLowerCase() : '';
  return name.endsWith('.zip') || contentType === 'application/zip' || contentType === 'application/x-zip-compressed';
};

// Content-types whose bytes are a convertible Office/text document. Senders and
// Outlook mislabel attachments (a real spreadsheet saved as `report.jpg`), so when
// the filename extension would misroute but the content-type is one of these, the
// polymorphic reader routes by the content-type instead. Generic types
// (octet-stream) are absent, so a correctly-named file with a vague content-type
// still routes by its name (matching the zip-by-extension behaviour above).
const CONTENT_TYPE_EXTENSIONS: Readonly<Record<string, string>> = {
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
  'application/vnd.oasis.opendocument.spreadsheet': 'ods',
  'application/vnd.oasis.opendocument.text': 'odt',
  'application/vnd.oasis.opendocument.presentation': 'odp',
  'application/pdf': 'pdf',
  'application/msword': 'doc',
  'application/vnd.ms-excel': 'xls',
  'text/csv': 'csv',
  'message/rfc822': 'eml',
};

// Rename a fileAttachment to the extension its content-type implies, so the
// shared dispatch picks the right converter for a mislabelled file. A
// non-file attachment, and a content-type outside the map, pass through.
//
// The name given here is consumed only by `extensionOf` inside the dispatch
// and never reaches the output envelope, so the extension is the whole
// payload and the original stem is not worth carrying. Preserving it used to
// cost four branches (no dot, empty name, an already-correct extension) whose
// outcomes were indistinguishable downstream: `report.jpg` renamed to
// `report.csv` and to `attachment.csv` both route to the CSV converter, which
// left the mutation gate unable to tell a correct rename from a broken one.
const nameByContentType = (a: Record<string, unknown>): Record<string, unknown> => {
  if (a['@odata.type'] !== '#microsoft.graph.fileAttachment') return a;
  const contentType = typeof a['contentType'] === 'string' ? a['contentType'].toLowerCase() : '';
  const ext = Object.hasOwn(CONTENT_TYPE_EXTENSIONS, contentType) ? CONTENT_TYPE_EXTENSIONS[contentType] : undefined;
  if (ext === undefined) return a;
  return { ...a, name: `attachment.${ext}` };
};

const createExecute =
  (converters: Converters): ReadCommand['execute'] =>
  async (graph: ReadGraph, params: Record<string, string>): Promise<Result<unknown, GraphError>> => {
    const parsed = schema.safeParse(params);
    if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
    const { messageId, attachmentId } = parsed.data;
    const includeMetadata = parsed.data.includeMetadata === 'true';
    const keepQuoted = parsed.data.keepQuoted === 'true';
    const { sheet, maxCells } = parsed.data;

    // Single fetch, then auto-route by content-type: a zip is unpacked + converted
    // entry-by-entry; everything else (docx/xlsx/pptx/odf/csv/pdf/.msg/.eml/legacy/text,
    // referenceAttachment, embedded item) goes through the markdown dispatch — so a
    // caller that just wants to "read this attachment" never has to pick the command.
    const attachmentPath = `/me/messages/${messageId}/attachments/${attachmentId}`;
    const fetched = await graph.get(attachmentPath);
    if (!fetched.ok) return fetched;
    const a = fetched.value as Record<string, unknown>;

    if (isZipAttachment(a)) {
      if (sheet !== undefined) return refuseSheet('this attachment is a zip archive');
      const contentBytes = a['contentBytes'];
      if (typeof contentBytes !== 'string') {
        return err({ type: 'api_error', status: 400, message: 'zip fileAttachment has no contentBytes to unpack (the attachment may be empty).' });
      }
      return convertZipArchive(converters, base64ToBytes(contentBytes), { includeMetadata, keepQuoted, maxCells });
    }
    return convertFetchedAttachment(converters, graph, nameByContentType(a), { includeMetadata, keepQuoted, sheet, maxCells }, MAIL_HINTS, attachmentPath);
  };

const meta: ReadCommandMeta = {
  summary:
    'Read an Outlook mail attachment whatever it is — one command that auto-routes by file type, preferring the content-type when the filename extension is misleading (a real `.jpg` that is actually a spreadsheet still converts), so a caller never has to choose between the convert-mail-attachment-* siblings. A `.zip` fileAttachment is unpacked and every entry converted (mirrors `convert-mail-attachment-zip-to-markdown`, returning the `{ count, files }` envelope; legacy GBK/CP437 names decoded). Any other attachment — docx/xlsx/pptx/odt/ods/odp + macro/template variants → markdown, csv → table, pdf → text layer (with `pageCount`), legacy .xls/.doc extracted, an inner Outlook .msg or raw .eml (by name or by the `message/rfc822` content-type) rendered recursively (quoted chain stripped unless `--keep-quoted true`), plain text passed through, referenceAttachment resolved via `/shares`, and itemAttachment (embedded mail/event/contact) rendered — goes through the same dispatch as `convert-mail-attachment-to-markdown` (returning its `{ contentType, size, text }` envelope). Images, scanned/image-only PDFs, and legacy .ppt return an actionable 415 pointing at `convert-mail-attachment-to-pdf` + a vision model or `get-mail-attachment` for the raw bytes. Pass `--include-metadata true` to append Office side-channel metadata. Use the explicit `convert-mail-attachment-to-markdown` / `-to-pdf` / `-zip` siblings only when you need to force a specific output format. This command converts; for the raw bytes (an image to look at, a workbook to re-upload, a file to open elsewhere) use `get-mail-attachment` with an output path, which writes the attachment as it is.',
  category: 'mail',
  graphMethod: 'GET',
  graphPathTemplate: '/me/messages/{message-id}/attachments/{attachment-id}',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/attachment-get',
  options: [
    { name: 'message-id', key: 'messageId', required: true, description: 'Outlook message ID. Returned by `list-mail-messages` or `list-mail-folder-messages`.' },
    { name: 'attachment-id', key: 'attachmentId', required: true, description: 'Attachment ID inside that message. Returned by `list-mail-attachments`.' },
    {
      name: 'include-metadata',
      key: 'includeMetadata',
      required: false,
      description:
        'Pass `--include-metadata true` to append each converted Office file’s side-channel metadata block (docx / xlsx / pptx / OpenDocument). No-op on images, embedded items, and plain text.',
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
    keepQuotedOption,
    SHEET_OPTION,
    MAX_CELLS_OPTION,
  ],
  example: "{read-bin} read-mail-attachment --message-id 'AAMkAD...' --attachment-id 'AAMkAD...attach1'",
  responseShape:
    'Polymorphic by attachment content-type. A zip → `{ count, files: [{ path, contentType, size, text } | { path, note }], truncated?, missing? }` (the convert-mail-attachment-zip-to-markdown shape). Everything else → `{ contentType: "text/markdown" | "text/plain", size, text, pageCount? }` (the convert-mail-attachment-to-markdown shape; `pageCount` present for PDF sources). Unsupported types (image / scanned PDF / legacy .ppt) return an api_error (415/400) naming the right next command.',
  producesBytes: true,
  effect: 'read',
  scopesRequired: ['Mail.Read'],
};

export { createExecute, meta, schema };
