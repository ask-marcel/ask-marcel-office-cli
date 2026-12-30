import { basename } from 'node:path';
import { z } from 'zod';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import { keepQuotedOption, keepQuotedSchemaField } from './mail-quote-stripper.ts';
import { bytesToMarkdown } from './markdown-dispatch.ts';
import type { ConversionHints } from './markdown-dispatch.ts';
import { extensionOf } from '@ask-marcel/office-core/use-cases/commands/text-passthrough.ts';
import { refuseSheet, SHEET_OPTION } from './xlsx-to-markdown.ts';
import { convertZipArchive } from './zip-archive-to-markdown.ts';
import type { Converters } from '../ports/converters.ts';
import type { ReadCommand, ReadOnlyFileSystem } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

/**
 * Convert a file ON DISK to markdown through the same `bytesToMarkdown`
 * dispatch every Graph-backed markdown command uses — the only command whose
 * input never touches Microsoft Graph (works offline, no login). The fetch
 * step was always the Graph-bound part; conversion is pure bytes-in/markdown-out.
 *
 * A `.zip` routes through the shared archive core (each entry converted, GBK
 * entry names decoded); everything else goes through the single-file dispatch.
 * What it can NOT do locally: `format=pdf` conversions (Graph renders those
 * server-side) and Loop/Fluid/Whiteboard (`format=html`, same reason).
 *
 * This is the one registry command executed via `executeLocal(fs, params)` —
 * the CLI wires its FileSystem in automatically (see `cli-shell.ts` and `run-registry-command.ts`). The Graph-shaped
 * `execute` exists because the public `commands` registry type requires it; it
 * redirects library consumers to `executeLocal`.
 */

const schema = z.object({
  path: z.string().min(1),
  includeMetadata: z.enum(['true', 'false']).optional(),
  inlineImages: z.enum(['true', 'false']).optional(),
  keepQuoted: keepQuotedSchemaField,
  includeImages: z.enum(['true', 'false']).optional(),
  sheet: z.string().min(1).optional(),
  maxCells: z
    .string()
    .regex(/^[1-9]\d*$/, 'must be a positive integer')
    .optional(),
});

// Local-context notes: the file is already on the caller's disk, so every
// unconvertible case points at reading it directly with a vision-capable model.
const LOCAL_HINTS: ConversionHints = {
  pdfNoText:
    'pdf has no extractable text layer — it looks scanned / image-only. Read the local file directly with a vision-capable model, or run OCR. `extract-local-file-images` returns the scanned page images as PNG.',
  legacyPpt:
    'ppt (legacy PowerPoint 97-2003, OLE binary) has no local markdown path — upload it to OneDrive and use `download-drive-item-as-pdf` (Graph renders legacy .ppt), or read the file directly with a vision-capable model.',
  image: (ext) => `${ext} is an image — read the file directly with a vision-capable model.`,
  generic: (ext) => `${ext} is not a convertible Office/text format. For formats Graph can render (rtf, …), upload the file to OneDrive and use \`download-drive-item-as-pdf\`.`,
};

const createExecuteLocal =
  (converters: Converters): NonNullable<ReadCommand['executeLocal']> =>
  async (fs: ReadOnlyFileSystem, params: Record<string, string>): Promise<Result<unknown, GraphError>> => {
    const parsed = schema.safeParse(params);
    if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
    const { path } = parsed.data;
    const includeMetadata = parsed.data.includeMetadata === 'true';
    const inlineImages = parsed.data.inlineImages === 'true';
    const keepQuoted = parsed.data.keepQuoted === 'true';
    const includeImages = parsed.data.includeImages === 'true';
    const maxCells = parsed.data.maxCells === undefined ? undefined : Number(parsed.data.maxCells);

    const bytes = await fs.readBytes(path);
    if (!bytes.ok) {
      if (bytes.error.type === 'not_found') return err({ type: 'api_error', status: 404, message: `local file not found: ${path}` });
      return err({ type: 'api_error', status: 500, message: `failed to read ${path}: ${bytes.error.message}` });
    }

    const name = basename(path);
    const { sheet } = parsed.data;
    if (extensionOf(name) === 'zip') {
      if (sheet !== undefined) return refuseSheet('this file is a zip archive');
      return convertZipArchive(converters, bytes.value, { includeMetadata, includeImages, keepQuoted, maxCells });
    }
    return bytesToMarkdown(converters, bytes.value, name, { includeMetadata, inlineImages, maxCells, keepQuoted, sheet }, LOCAL_HINTS);
  };

const execute = async (_graph: ReadGraph, _params: Record<string, string>): Promise<Result<unknown, GraphError>> =>
  err({
    type: 'api_error',
    status: 400,
    message:
      'convert-local-file-to-markdown reads a file on your disk, not Graph. Call `executeLocal(createLocalFileReader(), params)`: the read library exports `createLocalFileReader`. The CLI does this itself.',
  });

const meta: ReadCommandMeta = {
  summary:
    'Convert a file ON DISK to markdown — the only command that never calls Microsoft Graph (works offline, no login). Runs the same local pipelines as `download-drive-item-as-markdown`: docx (mammoth → turndown), xlsx (sheetjs tables, `--max-cells` OOM cap), pptx (per-slide text), odt/ods/odp, csv, pdf (text layer via unpdf), legacy OLE .xls / .doc, Outlook .msg and raw .eml (headers + body with the quoted reply chain stripped — `--keep-quoted true` restores it — and inline `cid:` images shown as placeholders, attachments converted recursively), html/htm through turndown, plain-text passthrough — and a `.zip` is unpacked with every contained file converted in one call (legacy GBK / CP437 entry names decoded, not mojibaked). What it canNOT do locally: convert TO pdf, and Loop/Fluid/Whiteboard sources — both need a Graph server round-trip (upload to OneDrive and use the drive-item siblings). Pass `--include-metadata true` for the Office side-channel metadata blocks; `--inline-images true` to embed docx images as base64 data URIs.',
  category: 'meta',
  graphMethod: 'GET',
  graphPathTemplate: '(local) reads {path} from the local filesystem; not a Graph endpoint',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/',
  options: [
    {
      name: 'path',
      key: 'path',
      required: true,
      description: 'Filesystem path of the file to convert (absolute, or relative to the current working directory). E.g. `./report.docx`, `/tmp/handover.zip`.',
    },
    {
      name: 'include-metadata',
      key: 'includeMetadata',
      required: false,
      description:
        'Pass `--include-metadata true` to append the converted Office file’s side-channel metadata block (`## DOCX metadata` / `## Workbook metadata` / `## PPTX metadata` / `## OpenDocument metadata`, etc.) after its body. Applies inside a `.zip` too.',
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
    keepQuotedOption,
    {
      name: 'inline-images',
      key: 'inlineImages',
      required: false,
      description:
        "Pass `--inline-images true` to embed a docx's images as base64 `data:` URIs. Default `false` — each image becomes an `[image: <alt>]` placeholder. No-op on non-docx sources.",
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
    {
      name: 'include-images',
      key: 'includeImages',
      required: false,
      description:
        'Pass `--include-images true` (a `.zip` only) to also extract each archive entry’s embedded images (docx/xlsx/pptx OOXML media parts, pdf page images) — every entry gains an `images: [{ path, contentType, sizeBytes, base64 }]` array (the same shape `extract-*-images` returns). Best-effort: an entry that carries no extractable images has no `images` key. Pair with the global `--output-dir` to write the images to disk (each image then carries `savedTo` instead of `base64`); more than 1 MB of inline images is refused with `inline_too_large`. Default `false`. Lets a caller OCR a secret pasted as a screenshot inside a zipped document.',
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
    {
      name: 'max-cells',
      key: 'maxCells',
      required: false,
      description:
        'Per-sheet cell cap (positive integer; default 50 000) for xlsx/csv sources. A sheet whose used range exceeds the cap renders as a truncation hint instead of a multi-hundred-MB table. No-op on other sources.',
    },
    SHEET_OPTION,
  ],
  example: '{read-bin} convert-local-file-to-markdown --path ./report.docx',
  responseShape:
    '`{ contentType: "text/markdown" | "text/plain", size, text, simplified? }` for a single file (`simplified: true` on an HTML page or a mail that was too much for markdown: its plain text, with a note above it); `{ count, files: [{ path, contentType, size, text } | { path, note }], missing? }` for a `.zip` (one entry per contained file, unsupported entries noted). With `--include-images true` each `.zip` entry also carries `images: [{ path, contentType, sizeBytes, base64 }]` when it has extractable embedded images. For a `.zip`, `missing[]` names what the answer does not hold: `{ part: "file", reason: "not-converted", name, error }` for each entry with a `note`, and `{ part: "file", reason: "limit", count, read }` for the entries after the first 100. With `--include-images true` a document whose images could not be read out is `{ part: "picture", reason: "unreadable", name, error }`. A missing file returns api_error 404 with the path. Pair with the global `--output-path` to land the markdown on disk; for a `.zip` the file holds every entry under a `# File: <entry path>` heading, and `files[]` loses its `text`.',
  producesBytes: true,
  effect: 'read',
};

export { execute, createExecuteLocal, meta, schema };
