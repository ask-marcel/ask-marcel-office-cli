import { describe, expect, it } from 'bun:test';
import { isTooMuchWork } from './html-work.ts';

// The smallest limit that an HTML text still keeps: its work.
const workOf = (html: string): number => {
  let [low, high] = [0, 1_000_000];
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (isTooMuchWork(html, middle)) low = middle + 1;
    else high = middle;
  }
  return low;
};

describe('the work of an HTML text', () => {
  it.each([
    { html: 'no tag, 1 < 2', work: 0 },
    { html: '<b>x</b>', work: 201 },
    { html: '<div><div>x</div></div>', work: 404 },
    { html: '<DIV>x</div >', work: 201 },
    { html: '<p><li><td><br><img src="x"><o:p/>', work: 600 },
    { html: '<div><span><span></div><div>', work: 507 },
    { html: '</div></span><div>', work: 301 },
    { html: '<div><div></span><div>', work: 408 },
    { html: '<div><q></div></q><div>', work: 504 },
    { html: '<div></div><q></div><q>', work: 505 },
    { html: '<!DOCTYPE html><div>', work: 101 },
    { html: 'a < b > c <div>', work: 101 },
    { html: '<!-- <div><div> --><div>', work: 101 },
    { html: '<div><!-- <div><div>', work: 101 },
    { html: '<div><div', work: 101 },
  ])('is $work for $html', ({ html, work }) => {
    expect(workOf(html)).toBe(work);
  });

  it('counts formats that no end tag closes, and three of those that are written the same way', () => {
    expect(workOf('<b>'.repeat(6)) - workOf('<q>'.repeat(6))).toBe((6 * 3 ** 2) / 3);
    expect(workOf(Array.from({ length: 6 }, (_, i) => `<font size=${i}>`).join('')) - workOf('<q>'.repeat(6))).toBe((6 * 6 ** 2) / 3);
    expect(workOf('</b><b>x</b><i>y</i>')).toBe(502);
    expect(workOf('<b><b class="x">y</b></b>')).toBe(404);
  });

  it('does not add up the places of links that no end tag closes, because the next one closes them', () => {
    const line = '<p>text <b>x</b> <a href="https://example.com/q">l</a></p>'.repeat(100);
    const parts = Array.from({ length: 90 }, (_, i) => `<h2><a name="s${i}">Part</h2>${line}`).join('');
    expect(isTooMuchWork(parts)).toBe(false);
    expect(workOf('<a name="1">x<nobr>y<a name="2">z<nobr>')).toBe(400);
  });

  it('lets a mail of 3 MB with 30 levels of tables through, and stops at open blocks without an end', () => {
    const cells = '<table style="border:0"><tr><td style="padding:0 1px"><img src="https://example.com/a.png"></td><td>text</td></tr></table>'.repeat(24_000);
    expect(cells.length).toBeGreaterThan(2_800_000);
    expect(isTooMuchWork('<table><tr><td>'.repeat(30) + cells + '</td></tr></table>'.repeat(30))).toBe(false);
    expect(isTooMuchWork('<div>'.repeat(20_000))).toBe(true);
    expect(isTooMuchWork(Array.from({ length: 1000 }, (_, i) => `<p><font size=${i}>x`).join(''))).toBe(true);
  });
});
