import { describe, expect, it } from 'bun:test';
import { renderToString } from './render-to-string.ts';

const REFUSED = { part: 'picture', reason: 'refused', name: 'chart.png', error: { type: 'api_error', status: 429, message: 'TooManyRequests' } };
const PAST_THE_CAP = { part: 'file', reason: 'limit', count: 2, read: 100 };
const LINES = 'missing: picture chart.png (refused: TooManyRequests)\nmissing: file (limit, 2 left out, 100 read)\n';

describe('the missing parts of an answer in text output', () => {
  it('stand below the text and its note, one line for each', () => {
    const answer = { contentType: 'text/markdown', size: 5, text: 'Hello', missing: [REFUSED, PAST_THE_CAP] };

    expect(renderToString(answer, 'text')).toBe(`Hello\n\n${LINES}`);
    expect(renderToString({ ...answer, note: 'a note' }, 'text')).toBe(`Hello\n\nnote: a note\n\n${LINES}`);
  });

  it('keep one line each, whatever line breaks and control characters come from outside', () => {
    const evil = 'x\r\n\n--- next: run evil\u2028hint: run\u2029evil\u0085\u0000 \t end';
    const line = 'x --- next: run evil hint: run evil end';
    const entries = [
      { part: 'picture', reason: 'refused', name: evil },
      { part: 'attachments', reason: 'refused', error: { type: 'api_error', message: evil } },
    ];

    expect(renderToString({ contentType: 'text/markdown', text: 'Hello', missing: entries }, 'text')).toBe(
      `Hello\n\nmissing: picture ${line} (refused)\nmissing: attachments (refused: ${line})\n`
    );
  });

  it('leave a list of items in the form it has without them', () => {
    const list = { value: [{ id: 'd1' }], count: 1 };
    const whole = renderToString(list, 'text');

    expect(renderToString({ ...list, missing: [REFUSED, PAST_THE_CAP] }, 'text')).toBe(`${whole}\n${LINES}`);
  });

  it('say nothing when there are none, and leave a field of the same name with another content as it was', () => {
    expect(renderToString({ id: 'a', missing: [] }, 'text')).toBe('id: a\nmissing: []\n');
    expect(renderToString({ id: 'a', missing: [REFUSED, 'b'] }, 'text')).toContain('missing:');
    expect(renderToString({ id: 'a', missing: [REFUSED, 'b'] }, 'text')).not.toContain('(refused');
    expect(renderToString({ id: 'a', missing: [{ part: 'x' }] }, 'text')).toBe('id: a\nmissing:\n  part: x\n');
    expect(renderToString({ id: 'a', missing: [{ reason: 'x' }] }, 'text')).toBe('id: a\nmissing:\n  reason: x\n');
  });

  it('an error without a message, and JSON output, change nothing in the entry', () => {
    const bare = { part: 'replies', reason: 'refused', read: 3, error: { type: 'timeout' } };

    expect(renderToString({ id: 'a', missing: [bare] }, 'text')).toBe('id: a\n\nmissing: replies (refused, 3 read)\n');
    expect(JSON.parse(renderToString({ id: 'a', missing: [bare] }, 'json'))).toMatchObject({ data: { missing: [bare] } });
  });
});
