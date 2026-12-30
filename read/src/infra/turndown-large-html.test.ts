import { describe, expect, it } from 'bun:test';
import { htmlToMarkdown, stripHtmlToText } from './turndown-adapter.ts';

/*
 * HTML that is large or deep. Each level of tables inside tables doubled the work,
 * so a mail of 3 MB never ended. The sizes here are large enough that the code from
 * before the repair passes the time limit of a test, and small enough that it ends.
 */

const markdownOf = (html: string): string => {
  const result = htmlToMarkdown(html);
  return result.ok ? result.value : `error: ${result.error.type}`;
};

const row = (...cells: ReadonlyArray<string>): string => ['<tr>', ...cells.map((cell) => `<td>${cell}</td>`), '</tr>'].join('');
const table = (...rows: ReadonlyArray<string>): string => `<table><tbody>${rows.join('')}</tbody></table>`;
const wrapped = (levels: number, html: string): string => (levels === 0 ? html : table(row(wrapped(levels - 1, html))));
const beside = (levels: number, html: string): string => (levels === 0 ? html : table(row('x', beside(levels - 1, html))));
const NOTE = '> _this HTML is too large or too deeply nested for markdown; showing its plain text, without its links and pictures_';

describe('tables inside tables', () => {
  it('converts a page below 14 layout tables, the same as the page alone', () => {
    const parts = Array.from({ length: 40 }, (_, i) => ['<p>Page ', i, '</p>', table(row('Old', 'New'), row(`a${i}`, `<b>b${i}</b>`))]);
    const page = parts.flat().join('');
    expect(markdownOf(wrapped(14, page))).toBe(markdownOf(page));
    expect(markdownOf(page)).toStartWith('Page 0\n\n| Old | New |\n| --- | --- |\n| a0 | **b0** |\n\nPage 1\n\n');
  });

  it('keeps each text of 14 tables in the cells of tables, on one line', () => {
    const [first = '', ...rest] = markdownOf(beside(14, 'last')).split('\n');
    expect([...first.matchAll(/[a-z]+/g)].map(String)).toEqual([...Array.from({ length: 14 }, () => 'x'), 'last']);
    expect(rest).toEqual(['| --- | --- |']);
  });

  it('escapes the pipe of an inner table once for each level around it', () => {
    expect(markdownOf(beside(2, 'a|b'))).toBe('| x | \\| x \\| a\\\\|b \\| \\| --- \\| --- \\| |\n| --- | --- |');
  });

  it('converts a table with a header row in a layout table, and a layout table in a table with a header row', () => {
    const headed = '<table><tr><th>Key</th><th>Value</th></tr><tr><td>a</td><td>1</td></tr></table>';
    expect(markdownOf(wrapped(3, headed))).toBe('| Key | Value |\n| --- | --- |\n| a | 1 |');
    expect(markdownOf(`<table><tr><th>Key</th></tr><tr><td>${wrapped(2, 'deep')}</td></tr></table>`)).toBe('| Key |\n| --- |\n| \ndeep\n\n |');
  });

  it('converts the cells of a table in preformatted text and in code as text cells, as before', () => {
    expect(markdownOf(`<pre>${table(row('a\n  b_c', table(row('d *'))))}</pre>`)).toBe('| a b\\_c | d \\* |\n| --- | --- |');
    expect(markdownOf(`<code>${table(row('a_b'))}</code>`)).toBe('`   a\\_b   `');
  });

  it('finds the first row of a table below its caption, and takes a table with no row for an empty one', () => {
    expect(markdownOf('<table><caption>Sum</caption><thead><tr><td>a</td><td>b</td></tr></thead></table>')).toContain('| a | b |');
    expect(markdownOf('<p>one</p><table><tbody></tbody></table><p>two</p>')).toBe('one\n\ntwo');
  });
});

describe('many parts side by side', () => {
  it('converts 40,000 paragraphs, and joins them as it joins two', () => {
    const lines = Array.from({ length: 40_000 }, (_, i) => `Line ${i} of a long page`);
    expect(markdownOf(lines.map((line) => `<p>${line}</p>`).join('')) === lines.join('\n\n')).toBe(true);
  });

  it('keeps the spaces and the line breaks between 300 parts of a line', () => {
    const parts = Array.from({ length: 100 }, (_, i) => `<b>b${i}</b> <i>i${i}</i><br>`);
    expect(markdownOf(`<div>${parts.join('')}</div>`)).toBe(Array.from({ length: 100 }, (_, i) => `**b${i}** _i${i}_`).join('  \n'));
  });

  it('keeps a list, a table and a row with more than 100 parts', () => {
    const numbers = Array.from({ length: 150 }, (_, i) => String(i));
    const items = numbers.map((n) => `<li>${n}</li>`).join('');
    expect(markdownOf(`<ul>${items}</ul>`)).toBe(numbers.map((n) => `-   ${n}`).join('\n'));
    const rows = numbers.map((n) => `| ${n} | x |`);
    const cells = numbers.map((n) => `<tr><td>${n}</td><td>x</td></tr>`).join('');
    expect(markdownOf(`<table>${cells}</table>`)).toBe([rows[0], '| --- | --- |', ...rows.slice(1)].join('\n'));
    expect(markdownOf(`<table><tr><th>N</th><th>X</th></tr>${cells}</table>`)).toBe(['| N | X |', '| --- | --- |', ...rows].join('\n'));
    const head = numbers.map((n) => `<th>${n}</th>`).join('');
    expect(markdownOf(`<table><tr>${head}</tr></table>`)).toBe(`| ${numbers.join(' | ')} |\n|${' --- |'.repeat(150)}`);
  });

  it('keeps the space at the start of a page', () => {
    expect(markdownOf('&nbsp;<b>a</b>')).toBe('\u00A0**a**');
  });
});

describe('HTML that is too much work', () => {
  it('shows the plain text of 20,000 open blocks, with a note', () => {
    expect(markdownOf(`<p>Dear Kim,</p>${'<div>x '.repeat(20_000)}`)).toStartWith(`${NOTE}\n\nDear Kim,\nx x x`);
  });

  it('shows only the note when there is no text', () => {
    expect(markdownOf('<div>'.repeat(20_000))).toBe(NOTE);
  });

  it('leaves out 20,000 styles and scripts from the plain text, in any case of letters', () => {
    const text = stripHtmlToText('<STYLE>p{}</Style><p>a</p><script>b</SCRIPT>'.repeat(20_000));
    expect(text === Array.from({ length: 20_000 }, () => 'a').join('\n')).toBe(true);
    // A capital letter that is two letters long in lower case moved the end of the style.
    expect(stripHtmlToText(`${'\u0130'.repeat(9)}<style>p{}</style>text`)).toBe(`${'\u0130'.repeat(9)}text`);
  });
});
