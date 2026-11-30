import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { CONVERTERS } from '../../infra/converters.ts';
import { buildSampleXlsx } from '../../test-helpers/office-fixtures.ts';
import { buildXlsxWithDeclaredRange, NAME_AGE_ROWS } from '../../test-helpers/padded-xlsx-fixtures.ts';
import type { Converters } from '../ports/converters.ts';
import { xlsxToMarkdown } from './xlsx-to-markdown.ts';

const HINT_TAIL =
  "Raise the cap with `--max-cells <N>`, with `--output-path` to land a large render on disk; a workbook in OneDrive or SharePoint also reads band-by-band through `get-excel-used-range`, then `get-excel-range --address 'A1:Cn'` per band._";

const textOf = async (converters: Converters, bytes: Uint8Array, maxCells?: number): Promise<string> => {
  const result = await xlsxToMarkdown(converters, bytes, maxCells === undefined ? {} : { maxCells });
  if (!result.ok) throw new Error(`expected ok, got ${result.error.type}`);
  return result.value.text;
};

describe('xlsxToMarkdown on a sheet whose declared range is larger than its data', () => {
  it('renders a table of the two rows and the two columns that have data when the sheet declares 5,000 rows and 26 columns', async () => {
    expect(await textOf(CONVERTERS, await buildXlsxWithDeclaredRange('A1:Z5000', NAME_AGE_ROWS))).toBe('## Data\n\n| Name | Age |\n| --- | --- |\n| Alice | 30 |');
  });

  it('renders the same table when the sheet declares the full grid (A1:XFD1048576)', async () => {
    expect(await textOf(CONVERTERS, await buildXlsxWithDeclaredRange('A1:XFD1048576', NAME_AGE_ROWS))).toBe('## Data\n\n| Name | Age |\n| --- | --- |\n| Alice | 30 |');
  });
});

describe('xlsxToMarkdown and the cell cap', () => {
  it('prints the header and the hint with the rows and the columns of each sheet over the cap', async () => {
    expect(await textOf(CONVERTERS, buildSampleXlsx(), 4)).toBe(
      [
        `## Sheet1\n\n> _Table omitted: this sheet's used range is ~9 cells (3 rows × 3 cols), over the \`--max-cells\` 4 render cap. ${HINT_TAIL}`,
        `## Sheet2\n\n> _Table omitted: this sheet's used range is ~6 cells (3 rows × 2 cols), over the \`--max-cells\` 4 render cap. ${HINT_TAIL}`,
      ].join('\n\n')
    );
  });

  it('prints the hint from the size that the converter gives for a sheet that it did not convert', async () => {
    const converters: Converters = { ...CONVERTERS, readSheetsAsCsv: async () => ok([{ name: 'Big', csv: '', oversized: { rows: 1000, columns: 80 } }]) };
    expect(await textOf(converters, new Uint8Array())).toBe(
      `## Big\n\n> _Table omitted: this sheet's used range is ~80,000 cells (1,000 rows × 80 cols), over the \`--max-cells\` 50,000 render cap. ${HINT_TAIL}`
    );
  });

  it('gives the converter the cap of the caller, or 50,000 when the caller gives none, so that the converter can stop before the CSV step', async () => {
    const converters: Converters = { ...CONVERTERS, readSheetsAsCsv: async (_bytes, maxCells) => ok([{ name: 'Cap', csv: `cap\n${String(maxCells)}` }]) };
    expect(await textOf(converters, new Uint8Array())).toBe('## Cap\n\n| cap |\n| --- |\n| 50000 |');
    expect(await textOf(converters, new Uint8Array(), 7)).toBe('## Cap\n\n| cap |\n| --- |\n| 7 |');
  });
});
