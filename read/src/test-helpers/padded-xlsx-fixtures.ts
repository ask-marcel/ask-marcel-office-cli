import JSZip from 'jszip';

/*
 * Workbooks whose declared range (`<dimension>`) is much larger than their
 * data. SheetJS cannot write them: its writer walks the full declared range.
 * So each fixture is raw OOXML in a zip, with one sheet named `Data`.
 */

const CONTENT_TYPES =
  '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>';
const ROOT_RELS =
  '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
const WORKBOOK =
  '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>';
const WORKBOOK_RELS =
  '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
const STYLES =
  '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyFill="1"/></cellXfs></styleSheet>';

/** One cell with text, for example `textCell('A1', 'Name')`. */
const textCell = (address: string, text: string): string => `<c r="${address}" t="inlineStr"><is><t>${text}</t></is></c>`;

/** One cell that has a format and no value, as Excel writes for a formatted full column. */
const styledEmptyCell = (address: string): string => `<c r="${address}" s="1"/>`;

/** One `<row>`: the row number (1-based) and its cells. */
const row = (number: number, cells: ReadonlyArray<string>): string => `<row r="${number}">${cells.join('')}</row>`;

/** A workbook with one sheet `Data` that declares `dimension` and holds `rows`. */
const buildXlsxWithDeclaredRange = async (dimension: string, rows: ReadonlyArray<string>): Promise<Uint8Array> => {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('_rels/.rels', ROOT_RELS);
  zip.file('xl/workbook.xml', WORKBOOK);
  zip.file('xl/_rels/workbook.xml.rels', WORKBOOK_RELS);
  zip.file('xl/styles.xml', STYLES);
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="${dimension}"/><sheetData>${rows.join('')}</sheetData></worksheet>`
  );
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
};

/** Two rows of data (`Name,Age` and `Alice,30`) in A1:B2. */
const NAME_AGE_ROWS: ReadonlyArray<string> = [row(1, [textCell('A1', 'Name'), textCell('B1', 'Age')]), row(2, [textCell('A2', 'Alice'), textCell('B2', '30')])];

export { buildXlsxWithDeclaredRange, NAME_AGE_ROWS, row, styledEmptyCell, textCell };
