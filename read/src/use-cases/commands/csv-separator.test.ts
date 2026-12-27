import { describe, expect, it } from 'bun:test';
import { bytesToMarkdown, NESTED_HINTS } from './markdown-dispatch.ts';
import { CONVERTERS } from '../../infra/converters.ts';

/*
 * The separator of a CSV file. Excel writes a `;` in the countries where the
 * comma is the decimal sign; such a file came out as one column.
 */

const tableOf = async (csv: string, maxCells?: number): Promise<ReadonlyArray<string>> => {
  const answer = await bytesToMarkdown(CONVERTERS, new TextEncoder().encode(csv), 'Figures.csv', { maxCells }, NESTED_HINTS);
  return answer.ok ? (answer.value as { readonly text: string }).text.split('\n') : [answer.error.message];
};

const AB = ['| a | b |', '| --- | --- |'];

describe('a CSV file', () => {
  it.each([
    ['a semicolon', 'a;b\n1;2\n', [...AB, '| 1 | 2 |']],
    ['a semicolon and decimal commas in each row', 'a;b\n1,5;2,5\n3,5;4,5\n', [...AB, '| 1,5 | 2,5 |', '| 3,5 | 4,5 |']],
    ['a semicolon, decimal commas and no row of names', '1,50;2,50\n3,50;4,50\n', ['| 1,50 | 2,50 |', '| --- | --- |', '| 3,50 | 4,50 |']],
    ['a semicolon, quotes, and a semicolon, a comma and a new line in a cell', '"a";b\r\n"1;2,3\n4";5\r\n', [...AB, '| 1;2,3 4 | 5 |']],
    ['a semicolon below a title with a comma', 'Sales, north\na;b\n1;2\n', ['| Sales, north |  |', '| --- | --- |', '| a | b |', '| 1 | 2 |']],
    ['a tab', 'a\tb\n1,5\t2\n', [...AB, '| 1,5 | 2 |']],
    ['a comma', 'a,b\n1,2\n', [...AB, '| 1 | 2 |']],
    ['a comma, with semicolons in the text of a cell', 'a,b\n1,x; y\n2,x; y\n', [...AB, '| 1 | x; y |', '| 2 | x; y |']],
    ['a comma, with a semicolon and a tab in quotes', 'a,b\n"1;2","x\ty"\n"3;4","x\ty"\n', [...AB, '| 1;2 | x\ty |', '| 3;4 | x\ty |']],
    ['a comma, with rows of many widths of semicolons', 'a,b\n1,x;\n2,x;;\n3,x;;;\n', [...AB, '| 1 | x; |', '| 2 | x;; |', '| 3 | x;;; |']],
    ['no separator', 'a\n1\n', ['| a |', '| --- |', '| 1 |']],
  ])('with %s is read in its columns', async (_name, csv, expected) => {
    expect(await tableOf(csv)).toEqual(expected);
  });

  it.each([
    ['sep=;\r\na;b\r\n1,2;3\r\n', '| 1,2 | 3 |'],
    ['SEP=|\na|b\n1;2|3\n', '| 1;2 | 3 |'],
  ])('that names its separator in the first line is read with it, and that line is no row', async (csv, row) => {
    expect(await tableOf(csv)).toEqual([...AB, row]);
  });

  it('that has the words of that line anywhere else keeps them', async () => {
    expect(await tableOf('a;sep=.\n1;2\n')).toEqual(['| a | sep=. |', '| --- | --- |', '| 1 | 2 |']);
    expect(await tableOf('sep=;;\n1;2;3\n')).toEqual(['| sep= |  |  |', '| --- | --- | --- |', '| 1 | 2 | 3 |']);
  });

  // Each of these is right at the commas, so it stays as it was.
  it.each([
    ['one semicolon in each row, and no row of names', '1,Robin,red;blue\n2,Sam,green;grey\n', '| 1 | Robin | red;blue |'],
    ['an HTML sign in each row', '1,Tom &amp; Kim\n2,A &amp;B\n', '| 1 | Tom &amp; Kim |'],
    ['a semicolon in the names and in each row', 'id,name,tags (a;b)\n1,Robin,x;y\n2,Sam,x;y\n', '| id | name | tags (a;b) |'],
    ['a tab in each row', '1,a\tb,c\n2,d\te,f\n', '| 1 | a\tb | c |'],
    ['rows of more commas than names', 'id,name\n1,Robin,x;y\n2,Sam,x;y,z\n3,Kim,x;y,z,w\n', '| id | name |  |  |  |'],
    ['numbers with semicolons under names with a comma', 'id,marks\n1,10;20\n2,30;40\n', '| id | marks |'],
    ['one row with no semicolon below', '1;x,2\n3;y,4\n5,6\n', '| 1;x | 2 |'],
    ['semicolons in numbers that are not whole', 'x;1,\n;,5\n', '| x;1 |  |'],
    ['numbers of too many commas', '1,2,3;4\n5,6,7;8\n', '| 1 | 2 | 3;4 |'],
    ['a text below names of two columns', 'name;place\nKim;Main Road, North\n', '| name;place |  |'],
    ['a row of another width below names of three columns', 'a;b;c\n1;x, y;2\n3;z\n', '| a;b;c |  |'],
    ['a comma in one of three names', 'a;b, c;d\n1;2;3\n', '| a;b |  c;d |'],
  ])('with commas and %s is read at its commas', async (_name, csv, first) => {
    expect((await tableOf(csv))[0]).toBe(first);
  });

  it.each([
    ['sentences', 'first; second\nthird; fourth\n', '| first; second |'],
    ['a list with a semicolon in the texts below its name', 'colours\nred;blue\ngreen;grey\n', '| colours |'],
    ['a semicolon in some rows', 'red;blue\ngreen\ngrey\nred;grey\nblue;grey\nred;blue\n', '| red;blue |'],
    ['a semicolon in rows of many widths', 'a;b\n1;2;3\n4;5;6;7\n', '| a;b |'],
  ])('of one column with %s stays one column', async (_name, csv, first) => {
    expect((await tableOf(csv))[0]).toBe(first);
  });

  it.each([
    ['an empty row below a title', 'Sales\n\na;b\n1;2\n', '| a | b |'],
    ['a note under the table', 'a;b\n1;2\n3;4\nEnd\n', '| a | b |'],
    ['numbers with commas of all kinds', 'a;b;c;d\n1.234,50;-3,5;12,5 %;1,234,567\n', '| 1.234,50 | -3,5 | 12,5 % | 1,234,567 |'],
    ['a text with a comma in a table of three columns', 'a;b;c\n1;Main Road, North;2\n', '| 1 | Main Road, North | 2 |'],
    ['a space behind some semicolons', 'a;b;c\n1; 2;3\n', '| 1 |  2 | 3 |'],
    ['a quoted title with a semicolon', '"x;y"\n\na;b\n1;2\n', '| a | b |'],
    ['more tabs than semicolons', 'a\tb;c\n1\t2\n3\t4;5\n', '| a | b;c |'],
  ])('with semicolons or tabs and %s is a table', async (_name, csv, row) => {
    expect(await tableOf(csv)).toContain(row);
  });

  it('is judged by its first 50 rows', async () => {
    const top = Array.from({ length: 50 }, () => 'c;d').join('\n');
    expect((await tableOf(`${top}\na,b\n`))[0]).toBe('| c | d |');
    expect((await tableOf(`${top.slice(4)}\na,b\n`))[0]).toBe('| c;d |  |');
  });

  it('is left out only when it has too many cells with commas as well, and then counts its real columns', async () => {
    expect((await tableOf('a;b;c\n1;2;3\n', 1))[0]).toStartWith("> _Table omitted: this sheet's used range is ~6 cells (2 rows × 3 cols)");
    expect(await tableOf('a;b;c\n1;2;3\n', 5)).toEqual(['| a;b;c |', '| --- |', '| 1;2;3 |']);
    expect(await tableOf('a;b;c\n1;2;3\n', 6)).toEqual(['| a | b | c |', '| --- | --- | --- |', '| 1 | 2 | 3 |']);
  });
});
