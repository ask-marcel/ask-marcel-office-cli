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
const PIXEL: Result<unknown, GraphError> = ok({ contentBytes: 'AAAA' });

type Attachment = {
  readonly id?: string;
  readonly name?: string;
  readonly contentType: string;
  readonly size: number;
  readonly isInline: boolean;
  readonly contentId?: string;
};

const picture = (id: string, more: Partial<Attachment> = {}): Attachment => ({
  id,
  name: `${id}.png`,
  contentType: 'image/png',
  size: 100,
  isInline: true,
  contentId: `${id}@mail`,
  ...more,
});
const shown = (...ids: ReadonlyArray<string>): string => ids.map((id) => `<p>Text <img src="cid:${id}@mail"></p>`).join('');

type Mail = {
  readonly body: string;
  readonly attachments: Result<unknown, GraphError> | ReadonlyArray<Attachment>;
  readonly bytes?: (id: string) => Result<unknown, GraphError>;
  readonly contentType?: string;
};

const listOf = (attachments: Mail['attachments']): Result<unknown, GraphError> => ('ok' in attachments ? attachments : ok({ value: attachments }));

const answerFor = async (mail: Mail, params: Record<string, string> = { inlineImages: 'true' }, name = 'convert-mail-to-markdown'): Promise<Record<string, unknown>> => {
  const graph = fakeReadGraph({
    get: async (path) => {
      if (path.includes('/attachments?')) return listOf(mail.attachments);
      if (path.includes('/attachments/')) return (mail.bytes ?? (() => PIXEL))(path.split('/').at(-1) ?? '');
      return ok({
        subject: 'Budget',
        hasAttachments: true,
        body: { contentType: mail.contentType ?? 'html', content: mail.body },
      });
    },
  });
  const ids: Record<string, string> = name === 'convert-mail-to-markdown' ? { messageId: 'm1' } : { groupId: 'g1', threadId: 't1', postId: 'p1' };
  const result = await commands[name]?.execute(graph, { ...ids, ...params });
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Record<string, unknown>;
};

const missingIn = async (...input: Parameters<typeof answerFor>): Promise<unknown> => (await answerFor(...input))['missing'];

describe('naming the pictures that a mail asked for and the answer does not hold', () => {
  it('a refused picture is given with its name and its error, for a mail and for a post of a group, and one that came is not', async () => {
    const mail: Mail = {
      body: shown('chart', 'photo'),
      attachments: [picture('chart'), picture('photo')],
      bytes: (id) => (id === 'chart' ? err(BUSY) : PIXEL),
    };
    for (const name of ['convert-mail-to-markdown', 'convert-group-post-to-markdown']) {
      const answer = await answerFor(mail, { inlineImages: 'true' }, name);

      expect(answer['missing']).toEqual([{ part: 'picture', reason: 'refused', name: 'chart.png', error: BUSY }]);
      expect(answer['text']).toContain('inline image: chart.png');
      expect(answer['text']).toContain('data:image/png;base64,AAAA');
      expect(answer['note']).toBeUndefined();
    }
  });

  it('a picture over 2 MB is too large, one without an id or without bytes is refused with no error', async () => {
    const attachments = [picture('big', { size: 2_000_001 }), picture('nameless', { id: undefined }), picture('empty')];
    const missing = await missingIn({
      body: shown('big', 'nameless', 'empty'),
      attachments,
      bytes: () => ok({}),
    });

    expect(missing).toEqual([
      { part: 'picture', reason: 'too-large', name: 'big.png' },
      { part: 'picture', reason: 'refused', name: 'nameless.png' },
      { part: 'picture', reason: 'refused', name: 'empty.png' },
    ]);
  });

  it('a file of another kind in the place of a picture is named so, and a reference that no inline picture answers to is not found', async () => {
    const attachments = [picture('page', { contentType: 'text/html' }), picture('loose', { isInline: false }), picture('odd', { contentType: 'text/html', name: '' })];
    const missing = await missingIn({
      body: shown('page', 'loose', 'odd', 'gone'),
      attachments,
    });

    expect(missing).toEqual([
      { part: 'picture', reason: 'not-a-picture', name: 'page.png' },
      { part: 'picture', reason: 'not-found', name: 'loose.png' },
      { part: 'picture', reason: 'not-a-picture', name: 'odd@mail' },
      { part: 'picture', reason: 'not-found', name: 'gone@mail' },
    ]);
  });

  it('a picture shown twice is named once', async () => {
    expect(
      await missingIn({
        body: shown('chart', 'chart'),
        attachments: [picture('chart')],
        bytes: () => err(BUSY),
      })
    ).toEqual([{ part: 'picture', reason: 'refused', name: 'chart.png', error: BUSY }]);
  });

  it('nothing is missing when every picture came, when the text shows none, and when pictures were not asked for', async () => {
    const refused = (): Result<unknown, GraphError> => err(BUSY);

    expect(
      await answerFor({
        body: shown('chart'),
        attachments: [picture('chart')],
      })
    ).not.toHaveProperty('missing');
    expect(
      await answerFor({
        body: '<p>Text</p><img src="https://contoso.example/x.png"><img alt="x">',
        attachments: [picture('chart')],
        bytes: refused,
      })
    ).not.toHaveProperty('missing');
    expect(
      await answerFor(
        {
          body: shown('chart', 'gone'),
          attachments: [picture('chart')],
          bytes: refused,
        },
        {}
      )
    ).not.toHaveProperty('missing');
  });

  it('an attachment without a kind, in the place of a picture, is not a picture', async () => {
    const kindless = { ...picture('odd'), contentType: null };

    expect(await missingIn({ body: shown('odd'), attachments: ok({ value: [kindless] }) })).toEqual([{ part: 'picture', reason: 'not-a-picture', name: 'odd.png' }]);
  });

  it('a list of attachments in an unreadable shape is named as missing, with no error', async () => {
    expect(await missingIn({ body: shown('chart'), attachments: ok({ value: 'x' }) })).toEqual([{ part: 'attachments', reason: 'refused' }]);
  });

  it('a refused list of attachments stays the one thing named, although its pictures are not there either', async () => {
    expect(await missingIn({ body: shown('chart'), attachments: err(BUSY) })).toEqual([{ part: 'attachments', reason: 'refused', error: BUSY }]);
  });

  it('a picture that is only in the quoted part is missing when that part is kept, and not when it was left out', async () => {
    const quotes = [
      {
        contentType: 'html',
        body: `<p>My answer</p><div id="appendonsend"></div>${shown('chart')}`,
      },
      {
        contentType: 'text',
        body: 'My answer\n\n-----Original Message-----\nFrom: Robin\n<img src="cid:chart@mail"> as said',
      },
    ];
    for (const quote of quotes) {
      const mail: Mail = {
        ...quote,
        attachments: [picture('chart')],
        bytes: () => err(BUSY),
      };
      const stripped = await answerFor(mail);

      expect(stripped['note']).toContain('quoted reply chain stripped');
      expect(stripped).not.toHaveProperty('missing');
      expect(await missingIn(mail, { inlineImages: 'true', keepQuoted: 'true' })).toEqual([{ part: 'picture', reason: 'refused', name: 'chart.png', error: BUSY }]);
    }
  });
});
