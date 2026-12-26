import { describe, expect, it } from 'bun:test';
import { renderCsvCapped } from './xlsx-to-markdown.ts';

// The reader of a CSV with quotes takes the text of a cell in whole runs. These are the places where a run ends.
const linesOf = (csv: string): ReadonlyArray<string> => renderCsvCapped(csv).split('\n');

describe('a CSV with quotes', () => {
  it.each([
    ['a quote in the middle of a cell', 'a,b\nx"y,z"w,v\n', ['| a | b |', '| --- | --- |', '| xy,zw | v |']],
    ['two quoted runs in one cell', 'a,b\n"x""y"z"w",v\n', ['| a | b |', '| --- | --- |', '| x"yzw | v |']],
    ['an empty quoted cell', 'a,b\n"",v\n', ['| a | b |', '| --- | --- |', '|  | v |']],
    ['a cell that is one quote', 'a,b\n"""",v\n', ['| a | b |', '| --- | --- |', '| " | v |']],
    ['a quote that is never closed', 'a,b\n1,"x,y', ['| a | b |', '| --- | --- |', '| 1 | x,y |']],
    ['a quote as the last letter', 'a,b\n1,x"', ['| a | b |', '| --- | --- |', '| 1 | x |']],
    ['the line ends of Windows', '"a",b\r\n1,2\r\n', ['| a | b |', '| --- | --- |', '| 1 | 2 |']],
    ['no line end after the last cell', '"a",b\n1,2', ['| a | b |', '| --- | --- |', '| 1 | 2 |']],
  ])('is read right with %s', (_name, csv, expected) => {
    expect(linesOf(csv)).toEqual(expected);
  });
});
