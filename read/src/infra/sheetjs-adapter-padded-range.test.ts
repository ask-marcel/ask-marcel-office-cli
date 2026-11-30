import { describe, expect, it } from 'bun:test';
import { buildSampleXlsx } from '../test-helpers/office-fixtures.ts';
import { buildXlsxWithDeclaredRange, NAME_AGE_ROWS, row, styledEmptyCell, textCell } from '../test-helpers/padded-xlsx-fixtures.ts';
import { readSheetsAsCsv } from './sheetjs-adapter.ts';

const COLUMNS = ['A', 'B', 'C', 'D', 'E', 'F'];

const sheetsOf = async (bytes: Uint8Array, maxCells?: number): Promise<ReadonlyArray<{ name: string; csv: string; oversized?: { rows: number; columns: number } }>> => {
  const result = await readSheetsAsCsv(bytes, maxCells);
  if (!result.ok) throw new Error(`expected ok, got ${result.error.type}`);
  return result.value;
};

describe('readSheetsAsCsv on a sheet whose declared range is larger than its data', () => {
  it('converts only the rows and the columns that have data when the sheet declares a range of 5,000 rows and 26 columns', async () => {
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:Z5000', NAME_AGE_ROWS));
    expect(sheets).toEqual([{ name: 'Data', csv: 'Name,Age\nAlice,30' }]);
  });

  it('converts a sheet that declares the full grid (A1:XFD1048576) to its two rows of data', async () => {
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:XFD1048576', NAME_AGE_ROWS));
    expect(sheets).toEqual([{ name: 'Data', csv: 'Name,Age\nAlice,30' }]);
  });

  it('ignores the cells that have a format and no value, below and to the right of the data', async () => {
    const styledRows = [3, 4, 5].map((number) =>
      row(
        number,
        COLUMNS.map((column) => styledEmptyCell(`${column}${String(number)}`))
      )
    );
    const paddedHeader = row(1, [textCell('A1', 'Name'), textCell('B1', 'Age'), styledEmptyCell('C1'), styledEmptyCell('F1')]);
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:F5', [paddedHeader, row(2, [textCell('A2', 'Alice'), textCell('B2', '30')]), ...styledRows]));
    expect(sheets).toEqual([{ name: 'Data', csv: 'Name,Age\nAlice,30' }]);
  });

  it('keeps an empty column and drops an empty row that are between cells with data', async () => {
    const rows = [row(1, [textCell('A1', 'left'), textCell('C1', 'right')]), row(4, [textCell('B4', 'below')])];
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:XFD1048576', rows));
    expect(sheets).toEqual([{ name: 'Data', csv: 'left,,right\n,below,' }]);
  });

  it('converts two rows that are a million rows apart, with a last cell in the last column of the grid, without a walk of the rows between them', async () => {
    const rows = [row(1, [textCell('A1', 'top'), textCell('XFD1', 'corner')]), row(1048576, [textCell('A1048576', 'bottom')])];
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:XFD1048576', rows));
    const lines = (sheets[0]?.csv ?? '').split('\n');
    expect(lines).toHaveLength(2);
    expect(lines[0]).toBe(`top${','.repeat(16383)}corner`);
    expect(lines[1]).toBe(`bottom${','.repeat(16383)}`);
  });

  it('starts at the first declared column and row, so a table that starts at C3 gets no empty column in front', async () => {
    const rows = [row(3, [textCell('C3', 'Name'), textCell('D3', 'Age')]), row(4, [textCell('C4', 'Alice'), textCell('D4', '30')])];
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('C3:Z900', rows));
    expect(sheets).toEqual([{ name: 'Data', csv: 'Name,Age\nAlice,30' }]);
  });

  it('leaves out a cell that is outside the declared range, as before', async () => {
    const rows = [row(1, [textCell('A1', 'outside')]), row(3, [textCell('B3', 'inside'), textCell('C3', 'kept'), textCell('E3', 'outside')]), row(9, [textCell('B9', 'outside')])];
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('B2:C4', rows));
    expect(sheets).toEqual([{ name: 'Data', csv: 'inside,kept' }]);
  });

  it('gives an empty CSV for a sheet that declares a large range and has no cell with data', async () => {
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:XFD1048576', [row(7, [styledEmptyCell('D7')])]));
    expect(sheets).toEqual([{ name: 'Data', csv: '' }]);
  });
});

describe('readSheetsAsCsv with a cell cap', () => {
  it('gives the size and no CSV for each sheet with more cells (rows with data × columns) than the cap', async () => {
    const sheets = await sheetsOf(buildSampleXlsx(), 4);
    expect(sheets).toEqual([
      { name: 'Sheet1', csv: '', oversized: { rows: 3, columns: 3 } },
      { name: 'Sheet2', csv: '', oversized: { rows: 3, columns: 2 } },
    ]);
  });

  it('converts a sheet that has exactly as many cells as the cap, and gives only the size of a sheet with one cell more', async () => {
    const sheets = await sheetsOf(buildSampleXlsx(), 6);
    expect(sheets).toEqual([
      { name: 'Sheet1', csv: '', oversized: { rows: 3, columns: 3 } },
      { name: 'Sheet2', csv: 'Product,Price\nWidget,9.99\nGadget,14.5' },
    ]);
  });

  it('counts the rows that have data, not the rows of the declared range, for the cap', async () => {
    const sheets = await sheetsOf(await buildXlsxWithDeclaredRange('A1:XFD1048576', NAME_AGE_ROWS), 4);
    expect(sheets).toEqual([{ name: 'Data', csv: 'Name,Age\nAlice,30' }]);
  });
});
