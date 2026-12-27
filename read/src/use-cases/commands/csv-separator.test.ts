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
    expect(await tableOf('a;sep=,\n1;2\n')).toEqual(['| a | sep=, |', '| --- | --- |', '| 1 | 2 |']);
    expect(await tableOf('sep=;;\n1;2;3\n')).toEqual(['| sep= |  |  |', '| --- | --- | --- |', '| 1 | 2 | 3 |']);
  });

  it('is judged by its first 50 rows', async () => {
    const top = Array.from({ length: 26 }, () => 'a,b').join('\n');
    const rest = Array.from({ length: 60 }, () => 'c;d').join('\n');
    expect((await tableOf(`${top}\n${rest}\n`))[0]).toBe('| a | b |');
    expect((await tableOf(`${top.slice(8)}\n${rest}\n`))[0]).toBe('| a,b |  |');
  });

  it('is left out only when it has too many cells with commas as well, and then counts its real columns', async () => {
    expect((await tableOf('a;b;c\n1;2;3\n', 1))[0]).toStartWith("> _Table omitted: this sheet's used range is ~6 cells (2 rows × 3 cols)");
    expect(await tableOf('a;b;c\n1;2;3\n', 5)).toEqual(['| a;b;c |', '| --- |', '| 1;2;3 |']);
    expect(await tableOf('a;b;c\n1;2;3\n', 6)).toEqual(['| a | b | c |', '| --- | --- | --- |', '| 1 | 2 | 3 |']);
  });
});
