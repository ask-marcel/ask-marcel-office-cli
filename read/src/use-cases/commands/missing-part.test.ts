import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { commands } from '../../composition/read-commands.ts';

const BUSY: GraphError = { type: 'api_error', status: 429, message: 'TooManyRequests', retryAfterSeconds: 30 };
const linkOf = (name: string): string => `https://contoso.sharepoint.com/sites/team/${name}.docx`;

// What a command gives as missing for one mail, or one post, whose parts are answered by `answer`.
const missingFrom = async (name: string, params: Record<string, string>, body: string, answer: (path: string) => Result<unknown, GraphError>): Promise<unknown> => {
  const message = { subject: 'Budget', hasAttachments: true, body: { contentType: 'html', content: body } };
  const graph = fakeReadGraph({ get: async (path) => (path.startsWith('/shares/') || path.includes('/attachments') ? answer(path) : ok(message)) });
  const result = await commands[name]?.execute(graph, params);
  return result?.ok === true ? (result.value as { readonly missing?: unknown }).missing : result;
};

const MAIL = { messageId: 'm1' };
const POST = { groupId: 'g1', threadId: 't1', postId: 'p1' };

describe('telling a program which part of an answer is missing', () => {
  it('a refused list of attachments is given with its error, for a mail and for a post of a group', async () => {
    for (const [name, params] of [
      ['convert-mail-to-markdown', MAIL],
      ['convert-group-post-to-markdown', POST],
    ] as const) {
      expect(await missingFrom(name, params, '<p>Hello</p>', () => err(BUSY))).toEqual([{ part: 'attachments', reason: 'refused', error: BUSY }]);
      expect(await missingFrom(name, params, '<p>Hello</p>', () => ok({ value: [] }))).toBeUndefined();
    }
  });

  it('a refused link is given with its address and its whole error, and one that opens is not', async () => {
    let asked = 0;
    const secondRefused = (): Result<unknown, GraphError> => {
      asked += 1;
      return asked % 2 === 0 ? err(BUSY) : ok({ id: 'i1', name: 'a.docx', parentReference: { driveId: 'd1' } });
    };
    const body = `<a href="${linkOf('a')}">a</a> <a href="${linkOf('b')}">b</a>`;

    for (const [name, params] of [
      ['extract-sharepoint-links-in-mail', MAIL],
      ['extract-sharepoint-links-in-group-post', POST],
    ] as const) {
      expect(await missingFrom(name, params, body, secondRefused)).toEqual([{ part: 'link', reason: 'refused', name: linkOf('b'), error: BUSY }]);
    }
  });

  it('the links after the first 25 are given as a count', async () => {
    const links = (count: number): string => Array.from({ length: count }, (_, at) => `<a href="${linkOf(String(at))}">x</a>`).join(' ');
    const opens = (): Result<unknown, GraphError> => ok({ id: 'i1', name: 'a.docx', parentReference: { driveId: 'd1' } });

    expect(await missingFrom('extract-sharepoint-links-in-mail', MAIL, links(28), opens)).toEqual([{ part: 'link', reason: 'limit', count: 3, read: 25 }]);
    expect(await missingFrom('extract-sharepoint-links-in-mail', MAIL, links(25), opens)).toBeUndefined();
  });
});
