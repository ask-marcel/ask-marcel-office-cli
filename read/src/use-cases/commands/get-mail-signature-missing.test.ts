import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { commands } from '../../composition/read-commands.ts';

const BUSY: GraphError = {
  type: 'api_error',
  status: 429,
  message: 'TooManyRequests',
  retryAfterSeconds: 30,
};
const logo = (id: string, size = 100): Record<string, unknown> => ({
  id,
  name: `${id}.png`,
  contentType: 'image/png',
  size,
  isInline: true,
  contentId: `${id}@sig`,
});

const answerFor = async (
  shown: ReadonlyArray<string>,
  list: Result<unknown, GraphError>,
  bytes: (id: string) => Result<unknown, GraphError> = () => ok({ contentBytes: 'AAAA' })
): Promise<Record<string, unknown>> => {
  const logos = shown.map((id) => `<img src="cid:${id}@sig">`).join('');
  const content = `<p>Hello <img src="cid:body@sig"></p><div id="Signature">Robin ${logos}</div>`;
  const graph = fakeReadGraph({
    get: async (path) => {
      if (path.includes('/attachments?')) return list;
      if (path.includes('/attachments/')) return bytes(path.split('/').at(-1) ?? '');
      return ok({
        body: { contentType: 'html', content },
        hasAttachments: false,
      });
    },
  });
  const result = await commands['get-mail-signature']?.execute(graph, {
    messageId: 'm1',
  });
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Record<string, unknown>;
};

describe('naming the pictures of a signature that did not come', () => {
  it('each picture left as a reference is given with its name and the reason, beside the same note as before', async () => {
    const answer = await answerFor(['a', 'b', 'c', 'gone'], ok({ value: [logo('a'), logo('b'), logo('c', 2_000_001)] }), (id) =>
      id === 'b' ? err(BUSY) : ok({ contentBytes: 'AAAA' })
    );

    expect(answer['missing']).toEqual([
      { part: 'picture', reason: 'refused', name: 'b.png', error: BUSY },
      { part: 'picture', reason: 'too-large', name: 'c.png' },
      { part: 'picture', reason: 'not-found', name: 'gone@sig' },
    ]);
    expect(answer['note']).toBe('2 inline images left as a cid: reference: b.png (100 B), c.png (2.0 MB)');
    expect(answer['inlinedImages']).toBe(1);
  });

  it('a refused list, and one in an unreadable shape, are given as the missing attachments', async () => {
    expect((await answerFor(['a'], err(BUSY)))['missing']).toEqual([{ part: 'attachments', reason: 'refused', error: BUSY }]);
    expect((await answerFor(['a'], ok({ value: 'x' })))['missing']).toEqual([{ part: 'attachments', reason: 'refused' }]);
  });

  it('nothing is missing when every picture of the signature came, and when it shows none', async () => {
    expect(await answerFor(['a'], ok({ value: [logo('a')] }))).not.toHaveProperty('missing');
    expect(await answerFor([], err(BUSY))).not.toHaveProperty('missing');
  });
});
