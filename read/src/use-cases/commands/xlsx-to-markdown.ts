import { z } from 'zod';
import type { CommandOptionMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { MarkdownEnvelope } from './docx-to-markdown.ts';
import { formatXlsxMetadata } from './xlsx-metadata-to-markdown.ts';
import { extractXlsxMetadata } from './xlsx-metadata.ts';
import type { Converters, SheetCsv } from '../ports/converters.ts';

type XlsxToMarkdownOptions = { readonly includeMetadata?: boolean; readonly maxCells?: number; readonly sheet?: string };

// A dense sheet renders a markdown table proportional to rows × cols, so a 49 MB
// workbook with a genuinely large used range builds a multi-hundred-MB string and
// OOMs the process (exit 144). Mirroring `get-excel-used-range --max-cells`, any
// sheet whose estimated cell count exceeds this cap is emitted as a header + a
// one-line hint pointing at the band-by-band Excel range commands, never the full
// table — and the cell count is measured WITHOUT materialising the table. For a
// workbook, the converter gets the cap and measures before it makes the CSV.
const DEFAULT_MAX_CELLS = 50_000;

// Parse CSV into records, quote-aware ACROSS newlines — so a quoted cell with an
// embedded newline (Excel Alt+Enter) stays one cell instead of splitting the row.
// Fast path when there are no quotes at all: no field can contain a separator, so
// a plain comma/line split is exact AND allocation-light for the huge-sheet case.
type CsvState = { readonly endsARun: ReadonlySet<string | undefined>; readonly records: string[][]; row: string[]; cell: string; inQuotes: boolean };

// A cell takes its text in whole runs, never letter by letter: that took about 38 bytes of memory for each letter.
// Inside a quoted cell the run ends at the next quote: a doubled one is a literal quote, a single one closes the cell.
// Returns how many characters it consumed.
const readQuoted = (csv: string, i: number, state: CsvState): number => {
  const quote = csv.indexOf('"', i);
  const end = quote === -1 ? csv.length : quote;
  state.cell += csv.slice(i, end);
  if (quote === -1) return end - i;
  if (csv[quote + 1] === '"') {
    state.cell += '"';
    return quote + 2 - i;
  }
  state.inQuotes = false;
  return quote + 1 - i;
};

// Outside quotes: a quote opens a cell, the separator ends one, a newline ends the row. Returns how many characters it consumed.
const readPlain = (csv: string, i: number, state: CsvState): number => {
  let end = i;
  while (end < csv.length && !state.endsARun.has(csv[end])) end += 1;
  if (end > i) {
    state.cell += csv.slice(i, end);
    return end - i;
  }
  const ch = csv[i];
  if (ch === '"') state.inQuotes = true;
  else if (ch !== '\r') {
    state.row.push(state.cell);
    state.cell = '';
  }
  if (ch === '\n') {
    state.records.push(state.row);
    state.row = [];
  }
  return 1;
};

const parseCsvRecords = (csv: string, separator: string): string[][] => {
  if (!csv.includes('"')) return csv.split('\n').map((line) => (line.endsWith('\r') ? line.slice(0, -1) : line).split(separator));
  const state: CsvState = { endsARun: new Set(['"', separator, '\n', '\r']), records: [], row: [], cell: '', inQuotes: false };
  let i = 0;
  while (i < csv.length) {
    i += state.inQuotes ? readQuoted(csv, i, state) : readPlain(csv, i, state);
  }
  state.row.push(state.cell);
  state.records.push(state.row);
  return state.records;
};

// Drop blank records (a lone empty cell from a blank line / trailing newline).
const parseNonEmptyRecords = (csv: string, separator = ','): string[][] => parseCsvRecords(csv, separator).filter((r) => !(r.length === 1 && r[0] === ''));

// A markdown table cell cannot contain a raw `|` (splits the column) or a newline
// (breaks the row) — escape the pipe, fold embedded newlines to a single space.
const escapeCell = (cell: string): string => cell.replace(/[\r\n]+/g, ' ').replace(/\|/g, '\\|');

const renderTable = (records: ReadonlyArray<ReadonlyArray<string>>, colCount: number): string => {
  const padRow = (row: ReadonlyArray<string>): string => `| ${Array.from({ length: colCount }, (_unused, i) => escapeCell(row[i] ?? '')).join(' | ')} |`;
  const separator = `| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`;
  return [padRow(records[0] ?? []), separator, ...records.slice(1).map(padRow)].join('\n');
};

const csvToMarkdownTable = (csv: string): string => {
  const records = parseNonEmptyRecords(csv);
  if (records.length === 0) return '';
  // Reduce, not `Math.max(...rows.map(…))`: spreading a huge sheet's row-lengths
  // overflows the engine's argument limit once a sheet exceeds ~1M rows.
  const colCount = records.reduce((max, r) => Math.max(max, r.length), 0);
  return renderTable(records, colCount);
};

// How a table left out by the cap begins, so a reader of the render (the diffs) can
// tell a sheet it did not compare from a sheet that did not change.
const OMITTED_TABLE_MARKER = '> _Table omitted:';

const truncationHint = (rows: number, columns: number, maxCells: number): string =>
  `${OMITTED_TABLE_MARKER} this sheet's used range is ~${(rows * columns).toLocaleString()} cells (${rows.toLocaleString()} rows × ${columns.toLocaleString()} cols), over the \`--max-cells\` ${maxCells.toLocaleString()} render cap. Raise the cap with \`--max-cells <N>\`, with \`--output-path\` to land a large render on disk; a workbook in OneDrive or SharePoint also reads band-by-band through \`get-excel-used-range\`, then \`get-excel-range --address 'A1:Cn'\` per band._`;

// Render a CSV to a markdown table, or a truncation hint when the cell count
// (rows × the widest row) exceeds `maxCells`. Parsing allocates ~O(input); the
// expensive O(rows×cols) table string is built only under the cap — so emitting
// the hint, not the table, is what protects against the multi-hundred-MB OOM.
const renderCsvCapped = (csv: string, maxCells: number = DEFAULT_MAX_CELLS, separator = ','): string => {
  const records = parseNonEmptyRecords(csv, separator);
  if (records.length === 0) return '';
  const columns = records.reduce((max, r) => Math.max(max, r.length), 0);
  if (records.length * columns > maxCells) return truncationHint(records.length, columns, maxCells);
  return renderTable(records, columns);
};

// Excel writes a CSV with the list separator of the country: a `;` where the comma is the decimal sign.
// On a tie the later one loses: `1,50;2,50` has a `;` in each record, and a file with commas has almost none.
const SEPARATORS = [';', '\t', ','] as const;
const SAMPLE_LETTERS = 65_536;
const SAMPLE_RECORDS = 50;

// How many of the records have the most frequent number of cells, when that is more than one.
const evenRecords = (sample: string, separator: string): number => {
  const counts = new Map<number, number>();
  for (const { length } of parseNonEmptyRecords(sample, separator).slice(0, SAMPLE_RECORDS)) if (length > 1) counts.set(length, (counts.get(length) ?? 0) + 1);
  return Math.max(0, ...counts.values());
};

const separatorOf = (csv: string): string => {
  const sample = csv.slice(0, SAMPLE_LETTERS);
  const scores = SEPARATORS.map((separator) => evenRecords(sample, separator));
  const best = Math.max(...scores);
  return best === 0 ? ',' : (SEPARATORS[scores.indexOf(best)] ?? ',');
};

// `sep=;` as the first line tells Excel the separator. It is no row of the table.
const SEP_LINE = /^sep=([^\r\n])\r?\n/i;

/**
 * A CSV file as a table: the separator is the one that the file names, or the one that gives the most records of the same width.
 * A file with more cells than the cap, but not when it is cut at its commas, keeps its text: it is given cut at its commas.
 */
const renderCsvFile = (csv: string, maxCells?: number): string => {
  const named = SEP_LINE.exec(csv);
  const table = named === null ? renderCsvCapped(csv, maxCells, separatorOf(csv)) : renderCsvCapped(csv.slice(named[0].length), maxCells, named[1]);
  if (!table.startsWith(OMITTED_TABLE_MARKER)) return table;
  const atCommas = renderCsvCapped(csv, maxCells);
  return atCommas.startsWith(OMITTED_TABLE_MARKER) ? table : atCommas;
};

// One `## SheetName` section per sheet, capping oversized sheets to a hint.
const csvToMarkdownSection = (name: string, csv: string, maxCells: number = DEFAULT_MAX_CELLS): string => {
  const body = renderCsvCapped(csv, maxCells);
  return body === '' ? `## ${name}` : `## ${name}\n\n${body}`;
};

// A sheet that the converter did not convert, because it has more cells than the
// cap: the header and the hint, from the size that the converter measured.
const sheetSection = ({ name, csv, oversized }: SheetCsv, maxCells: number): string =>
  oversized === undefined ? csvToMarkdownSection(name, csv, maxCells) : `## ${name}\n\n${truncationHint(oversized.rows, oversized.columns, maxCells)}`;

/** Every sheet, or only the one named by `--sheet` (case-insensitive); an unknown name lists the sheets there are. */
const narrowToSheet = (sheets: ReadonlyArray<SheetCsv>, wanted: string | undefined): Result<ReadonlyArray<SheetCsv>, GraphError> => {
  if (wanted === undefined) return ok(sheets);
  const chosen = sheets.filter(({ name }) => name.toLowerCase() === wanted.toLowerCase());
  if (chosen.length > 0) return ok(chosen);
  return err({ type: 'validation_error', message: `no sheet named "${wanted}" in this workbook; its sheets are: ${sheets.map(({ name }) => name).join(', ')}` });
};

const xlsxToMarkdown = async (converters: Converters, bytes: Uint8Array, opts: XlsxToMarkdownOptions = {}): Promise<Result<MarkdownEnvelope, GraphError>> => {
  const maxCells = opts.maxCells ?? DEFAULT_MAX_CELLS;
  const sheets = await converters.readSheetsAsCsv(bytes, maxCells);
  if (!sheets.ok) return sheets;
  const chosen = narrowToSheet(sheets.value, opts.sheet);
  if (!chosen.ok) return chosen;
  const sections = chosen.value.map((sheet) => sheetSection(sheet, maxCells));
  let md = sections.join('\n\n');
  if (opts.includeMetadata === true) {
    const meta = await extractXlsxMetadata(converters, bytes);
    if (!meta.ok) return meta;
    md = `${md}\n\n${formatXlsxMetadata(meta.value)}`;
  }
  // size = UTF-8 byte count; `md.length` is UTF-16 code units.
  return ok({ contentType: 'text/markdown', size: new TextEncoder().encode(md).byteLength, text: md });
};

const SHEET_OPTION: CommandOptionMeta = {
  name: 'sheet',
  key: 'sheet',
  required: false,
  description:
    'Workbooks only: render one sheet by name (case-insensitive) instead of every sheet, so a 14 MB workbook can be read a sheet at a time. An unknown name answers with the list of sheets; on anything but a workbook the flag is refused.',
};

// `--max-cells` wherever a workbook or CSV is rendered: the drive and local
// commands carry their own wording, written before this was shared.
const maxCellsField = z
  .string()
  .regex(/^[1-9]\d*$/, 'must be a positive integer')
  .transform(Number)
  .optional();

const MAX_CELLS_OPTION: CommandOptionMeta = {
  name: 'max-cells',
  key: 'maxCells',
  required: false,
  description:
    'Per-sheet cell cap (positive integer; default 50 000) for a workbook (xlsx, xls) or a CSV. A sheet whose used range (rows × cols) exceeds it renders as its `## SheetName` header plus a hint instead of a table that could run to hundreds of MB. Raise it to render a large sheet, with the global `--output-path` to land the render on disk.',
};

/** `--sheet` narrows a workbook; on anything else it is refused rather than silently ignored. */
const refuseSheet = (what: string): Result<never, GraphError> => err({ type: 'validation_error', message: `--sheet applies to a workbook (xlsx, xlsm, xls); ${what}` });

export {
  csvToMarkdownSection,
  csvToMarkdownTable,
  MAX_CELLS_OPTION,
  maxCellsField,
  OMITTED_TABLE_MARKER,
  refuseSheet,
  renderCsvCapped,
  renderCsvFile,
  SHEET_OPTION,
  xlsxToMarkdown,
};
export type { XlsxToMarkdownOptions };
