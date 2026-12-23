import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { commands } from '../../composition/read-commands.ts';

const command = commands['convert-team-channel-message-to-markdown'];
if (!command) throw new Error('convert-team-channel-message-to-markdown is not registered');

const CHANNEL = '19:abc@thread.tacv2';
const MESSAGE = `/teams/tm1/channels/${CHANNEL}/messages/1`;
const REPLIES = `${MESSAGE}/replies`;
const BUSY: GraphError = { type: 'api_error', status: 429, message: 'TooManyRequests', retryAfterSeconds: 30 };

const reply = (id: number): Record<string, unknown> => ({ id: String(id), createdDateTime: '2026-09-08T14:10:00Z', body: { contentType: 'html', content: `<p>Reply ${id}</p>` } });

// The post, and page after page of one reply each: `last` ends the thread, `refused` is answered with an error.
const missingFor = async (thread: { readonly last?: number; readonly refused?: number }): Promise<unknown> => {
  let page = 0;
  const graph = fakeReadGraph({
    get: async (path): Promise<Result<unknown, GraphError>> => {
      if (!path.startsWith(REPLIES)) return ok({ id: '1', body: { contentType: 'html', content: '<p>Budget</p>' } });
      page += 1;
      if (page === thread.refused) return err(BUSY);
      return ok({ value: [reply(page)], ...(page === thread.last ? {} : { '@odata.nextLink': `https://graph.microsoft.com/v1.0${REPLIES}?$skiptoken=${page}` }) });
    },
  });
  const result = await command.execute(graph, { teamId: 'tm1', channelId: CHANNEL, messageId: '1' });
  return result.ok ? (result.value as { readonly missing?: unknown }).missing : result;
};

describe('telling a program that replies are missing from a rendered post', () => {
  it('a refused read of the replies is given with its error and the number of replies that are there', async () => {
    expect(await missingFor({ refused: 1 })).toEqual([{ part: 'replies', reason: 'refused', read: 0, error: BUSY }]);
    expect(await missingFor({ refused: 3 })).toEqual([{ part: 'replies', reason: 'refused', read: 2, error: BUSY }]);
  });

  it('a post with more replies than ten pages is told apart from a refusal', async () => {
    expect(await missingFor({})).toEqual([{ part: 'replies', reason: 'limit', read: 10 }]);
  });

  it('a post with all of its replies, ten full pages too, has no such field', async () => {
    expect(await missingFor({ last: 1 })).toBeUndefined();
    expect(await missingFor({ last: 10 })).toBeUndefined();
  });
});
