import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { commands } from '../../composition/read-commands.ts';

const BUSY: GraphError = { type: 'api_error', status: 429, message: 'TooManyRequests', retryAfterSeconds: 30 };
const BASE = '/teams/tm1/channels/19:abc@thread.tacv2';
const SINCE = '2026-09-01T00:00:00Z';
const link = (path: string): string => `https://graph.microsoft.com/v1.0${path}`;
const repliesPath = (post: string, page: number): string => `${BASE}/messages/${post}/replies?$skiptoken=${page}`;

const message = (id: string, minute: number): Record<string, unknown> => ({
  id,
  messageType: 'message',
  createdDateTime: `2026-09-08T09:${String(minute).padStart(2, '0')}:00Z`,
  body: { contentType: 'html', content: `<p>Text ${id}.</p>` },
});
// A post whose first reply came with it, and whose other replies start at page 2.
const longPost = (id: string): Record<string, unknown> => ({ ...message(id, 0), replies: [message(`${id}-1`, 1)], 'replies@odata.nextLink': link(repliesPath(id, 2)) });

type Answer = { readonly text: string; readonly note: string; readonly missing?: unknown; readonly asked: ReadonlyArray<string> };

const transcriptOf = async (answer: (path: string) => Result<unknown, GraphError>, params: Record<string, string> = {}): Promise<Answer> => {
  const asked: string[] = [];
  const graph = fakeReadGraph({
    get: async (path) => {
      asked.push(path);
      return path.endsWith('?$select=displayName') ? ok({ displayName: 'General' }) : answer(path);
    },
  });
  const result = await commands['convert-team-channel-messages-to-markdown']?.execute(graph, { teamId: 'tm1', channelId: '19:abc@thread.tacv2', ...params });
  if (result?.ok !== true) throw new Error('the command failed');
  return { ...(result.value as Omit<Answer, 'asked'>), asked };
};

// Page `n` of the replies of a post holds one reply; `last` ends them.
const repliesPage = (path: string, last: number): Result<unknown, GraphError> => {
  const post = path.split('/').at(-2) ?? '';
  const page = Number(path.split('$skiptoken=')[1]);
  return ok({ value: [message(`${post}-${page}`, page)], ...(page === last ? {} : { '@odata.nextLink': link(repliesPath(post, page + 1)) }) });
};

describe('a transcript of a channel whose posts have more replies than one answer holds', () => {
  it('reads the other replies of each such post, in order below it, and then nothing is missing', async () => {
    const answer = await transcriptOf((path) => (path.includes('/replies?') ? repliesPage(path, 3) : ok({ value: [longPost('a'), message('b', 30)] })));

    expect(answer.asked.filter((path) => path.includes('/replies?'))).toEqual([repliesPath('a', 2), repliesPath('a', 3)]);
    expect(answer.text.match(/Text [\w-]+\./g)).toEqual(['Text a.', 'Text a-1.', 'Text a-2.', 'Text a-3.', 'Text b.']);
    expect(answer).not.toHaveProperty('missing');
  });

  it('shows a reply once when the next page repeats those that came with the post', async () => {
    const answer = await transcriptOf((path) =>
      path.includes('/replies?') ? ok({ value: [message('a-1', 1), message('a-2', 2), message('a-2', 2)] }) : ok({ value: [longPost('a')] })
    );

    expect(answer.text.match(/Text [\w-]+\./g)).toEqual(['Text a.', 'Text a-1.', 'Text a-2.']);
  });

  it('names the post whose other replies were refused, with the replies that came, and still reads the next post', async () => {
    const answer = await transcriptOf((path) => {
      if (path === repliesPath('a', 3)) return err(BUSY);
      return path.includes('/replies?') ? repliesPage(path, 3) : ok({ value: [longPost('a'), longPost('b')] });
    });

    expect(answer.missing).toEqual([{ part: 'replies', reason: 'refused', name: 'a', read: 2, error: BUSY }]);
    expect(answer.text).toContain('Text a-2.');
    expect(answer.text).toContain('Text b-3.');
  });

  it('stops after ten more pages of one post, and says so', async () => {
    const pages = async (last: number): Promise<Answer> => transcriptOf((path) => (path.includes('/replies?') ? repliesPage(path, last) : ok({ value: [longPost('a')] })));

    expect((await pages(12)).missing).toEqual([{ part: 'replies', reason: 'limit', name: 'a', read: 11 }]);
    expect(await pages(11)).not.toHaveProperty('missing');
  });
});

describe('a transcript that was cut at --max-pages', () => {
  const more = (): Result<unknown, GraphError> => ok({ value: [message('a', 0), message('b', 1)], '@odata.nextLink': link(`${BASE}/messages/delta?$skiptoken=2`) });

  it('names the posts after the cut, with the number that was read, beside the same note', async () => {
    const answer = await transcriptOf(more, { since: SINCE, maxPages: '2' });

    expect(answer.missing).toEqual([{ part: 'posts', reason: 'limit', read: 4 }]);
    expect(answer.note).toContain('truncated at --max-pages 2');
  });

  it('is not cut when the walk came to its end, or when only the newest page was asked for', async () => {
    expect(await transcriptOf(() => ok({ value: [message('a', 0)] }), { since: SINCE, maxPages: '1' })).not.toHaveProperty('missing');
    expect(await transcriptOf(more)).not.toHaveProperty('missing');
  });
});
