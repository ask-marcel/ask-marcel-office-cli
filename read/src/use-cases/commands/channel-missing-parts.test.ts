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
const CHANNEL = '19:abc@thread.tacv2';
const CHANNEL_PATH = `/teams/tm1/channels/${CHANNEL}`;
const hosted = (id: string): string => `https://graph.microsoft.com/v1.0${CHANNEL_PATH}/messages/1/hostedContents/${id}/$value`;

const PICTURES: Readonly<Record<string, Result<unknown, GraphError>>> = {
  good: ok({ contentType: 'image/png', size: 2_000_000, base64: 'AAAA' }),
  busy: err(BUSY),
  big: ok({ contentType: 'image/png', size: 2_000_001, base64: 'BBBB' }),
  page: ok({ contentType: 'text/html', size: 4, base64: 'PGI+' }),
  untyped: ok({ size: 4, base64: 'CCCC' }),
  empty: ok({ contentType: 'image/png', size: 4 }),
};
const MOVED = ok({ '@microsoft.graph.downloadUrl': 'https://files.example/a' });
const idIn = (path: string): string => path.split('/').at(-2) ?? '';

const answerFor = async (
  name: string,
  sources: ReadonlyArray<string>,
  inlineImages: string,
  channel: Result<unknown, GraphError> = ok({ displayName: 'General' })
): Promise<Record<string, unknown>> => {
  const pictures = sources.map((src) => `<img src="${src}">`).join('');
  const content = `<p>Budget</p>${pictures}`;
  const post = {
    id: '1',
    messageType: 'message',
    createdDateTime: '2026-09-08T14:10:00Z',
    body: { contentType: 'html', content },
  };
  const graph = fakeReadGraph({
    get: async (path) => {
      if (path === `${CHANNEL_PATH}?$select=displayName`) return channel;
      if (path === `${CHANNEL_PATH}/messages/1`) return ok(post);
      return ok({ value: path.includes('/replies?') ? [] : [post] });
    },
    getBinary: async (path) => (idIn(path) === 'moved' ? MOVED : (PICTURES[idIn(path)] ?? err(BUSY))),
  });
  const ids: Record<string, string> = name === 'convert-team-channel-message-to-markdown' ? { messageId: '1' } : {};
  const result = await commands[name]?.execute(graph, {
    teamId: 'tm1',
    channelId: CHANNEL,
    inlineImages,
    ...ids,
  });
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Record<string, unknown>;
};

const ONE_POST = 'convert-team-channel-message-to-markdown';
const TRANSCRIPT = 'convert-team-channel-messages-to-markdown';

describe('naming what a channel post or a transcript asked for and did not get', () => {
  it('each picture that could not be embedded is given with its address and the reason', async () => {
    const foreign = 'https://contoso.example/hostedContents/x/$value';
    const sources = [...Object.keys(PICTURES).map((id) => hosted(id)), foreign];
    for (const name of [ONE_POST, TRANSCRIPT]) {
      const answer = await answerFor(name, sources, 'true');

      expect(answer['missing']).toEqual([
        {
          part: 'picture',
          reason: 'refused',
          name: hosted('busy'),
          error: BUSY,
        },
        { part: 'picture', reason: 'too-large', name: hosted('big') },
        { part: 'picture', reason: 'not-a-picture', name: hosted('page') },
        { part: 'picture', reason: 'refused', name: hosted('untyped') },
        { part: 'picture', reason: 'refused', name: hosted('empty') },
        { part: 'picture', reason: 'not-found', name: foreign },
      ]);
      expect(answer['text']).toContain('data:image/png;base64,AAAA');
    }
  });

  it('an address is named without its query and its fragment, which can hold a key, and is asked for as it is', async () => {
    const answer = await answerFor(ONE_POST, [`${hosted('busy')}?tempauth=secret`, `${hosted('page')}#secret`, 'https://contoso.example/hostedContents/x?tempauth=secret'], 'true');

    expect(answer['missing']).toEqual([
      { part: 'picture', reason: 'refused', name: hosted('busy'), error: BUSY },
      { part: 'picture', reason: 'not-a-picture', name: hosted('page') },
      { part: 'picture', reason: 'not-found', name: 'https://contoso.example/hostedContents/x' },
    ]);
    expect(JSON.stringify(answer)).not.toContain('secret');
  });

  it('an answer that only points to another place is refused, and not of another kind', async () => {
    expect((await answerFor(ONE_POST, [hosted('moved')], 'true'))['missing']).toEqual([{ part: 'picture', reason: 'refused', name: hosted('moved') }]);
  });

  it('nothing is missing when every picture came, and when pictures were not asked for', async () => {
    for (const name of [ONE_POST, TRANSCRIPT]) {
      expect(await answerFor(name, [hosted('good')], 'true')).not.toHaveProperty('missing');
      expect(await answerFor(name, [hosted('busy')], 'false')).not.toHaveProperty('missing');
    }
  });

  it('a transcript whose channel name was refused says so, before its pictures, and still has its posts', async () => {
    const refused = await answerFor(TRANSCRIPT, [hosted('busy')], 'true', err(BUSY));

    expect(refused['missing']).toEqual([
      { part: 'value', reason: 'refused', name: 'channelName', error: BUSY },
      { part: 'picture', reason: 'refused', name: hosted('busy'), error: BUSY },
    ]);
    expect(refused['text']).toContain('Budget');
    expect(await answerFor(TRANSCRIPT, [], 'false', ok({}))).not.toHaveProperty('missing');
  });
});
