import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type * as SheetJs from 'xlsx';
import type { GraphError } from './graph-client.ts';
import type { SheetCsv } from '../use-cases/ports/converters.ts';

type SheetUtils = typeof SheetJs.utils;
type UsedCell = { readonly row: number; readonly column: number; readonly cell: SheetJs.CellObject };
type UsedSheet = { readonly sheet: SheetJs.WorkSheet; readonly rows: number; readonly columns: number };

// The test that SheetJS applies before it prints a cell: a value, or a formula that is not an array formula.
const printsText = (cell: SheetJs.CellObject): boolean => cell.v !== undefined || (cell.f !== undefined && cell.F === undefined);

const isInside = (range: SheetJs.Range, row: number, column: number): boolean => row >= range.s.r && row <= range.e.r && column >= range.s.c && column <= range.e.c;

// The cells of the declared range that SheetJS prints. This is a walk of the
// stored cells, never of the declared range: Excel can declare the full grid
// (A1:XFD1048576, 17 billion cells) for a sheet that holds two rows.
const usedCells = (utils: SheetUtils, sheet: SheetJs.WorkSheet, declared: SheetJs.Range): ReadonlyArray<UsedCell> => {
  const used: UsedCell[] = [];
  for (const address of Object.keys(sheet)) {
    if (address.startsWith('!')) continue;
    const { r: row, c: column } = utils.decode_cell(address);
    const cell = sheet[address] as SheetJs.CellObject;
    if (isInside(declared, row, column) && printsText(cell)) used.push({ row, column, cell });
  }
  return used;
};

// A copy that holds only the rows with data, one below the other, from the
// first declared column to the last column with data. The CSV step then walks
// rows with data × columns. Its text is the same: the step drops each empty row.
const usedSheet = (utils: SheetUtils, used: ReadonlyArray<UsedCell>, firstColumn: number): UsedSheet => {
  const rowNumbers = [...new Set(used.map(({ row }) => row))].sort((a, b) => a - b);
  const position = new Map(rowNumbers.map((row, index) => [row, index]));
  const lastColumn = used.reduce((max, { column }) => Math.max(max, column), firstColumn);
  const sheet: SheetJs.WorkSheet = { '!ref': utils.encode_range({ s: { r: 0, c: firstColumn }, e: { r: rowNumbers.length - 1, c: lastColumn } }) };
  for (const { row, column, cell } of used) sheet[utils.encode_cell({ r: position.get(row) ?? 0, c: column })] = cell;
  return { sheet, rows: rowNumbers.length, columns: lastColumn - firstColumn + 1 };
};

// One sheet as CSV, or only its size when it has more cells than the cap: the
// caller then prints a hint, and no CSV step runs on a sheet that is too large.
const sheetCsv = (utils: SheetUtils, name: string, sheet: SheetJs.WorkSheet | undefined, maxCells: number): SheetCsv => {
  const declared: unknown = sheet?.['!ref'];
  if (sheet === undefined || typeof declared !== 'string') return { name, csv: '' };
  const range = utils.decode_range(declared);
  const used = usedCells(utils, sheet, range);
  if (used.length === 0) return { name, csv: '' };
  const { sheet: compact, rows, columns } = usedSheet(utils, used, range.s.c);
  if (rows * columns > maxCells) return { name, csv: '', oversized: { rows, columns } };
  return { name, csv: utils.sheet_to_csv(compact, { blankrows: false }) };
};

const readSheetsAsCsv = async (bytes: Uint8Array, maxCells: number = Number.POSITIVE_INFINITY): Promise<Result<ReadonlyArray<SheetCsv>, GraphError>> => {
  try {
    // Lazy-load SheetJS (~181 ms init — the single heaviest dep) so non-Excel
    // commands don't pay for it at startup; loads on the first .xlsx/.xls/.csv
    // conversion only.
    const XLSX = await import('xlsx');
    const workbook = XLSX.read(bytes, { type: 'array' });
    return ok(workbook.SheetNames.map((name) => sheetCsv(XLSX.utils, name, workbook.Sheets[name], maxCells)));
  } catch (e) {
    return err({ type: 'api_error', status: 500, message: `xlsx parse failed: ${e instanceof Error ? e.message : String(e)}` });
  }
};

export { readSheetsAsCsv };
export type { SheetCsv };
