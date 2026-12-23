import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { TeamsRegion } from '@ask-marcel/office-core/domain/teams-region.ts';
import type { FetchFn } from '@ask-marcel/office-core/infra/graph-request.ts';
import { createWriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { TokenSource } from '@ask-marcel/office-core/use-cases/ports/token-source.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { runWrite } from '../../test-helpers/run-write.ts';

/*
 * Microsoft accepts a copy with 202 and makes it in the background. An error
 * after that does not mean that nothing was made: a part of a large folder can be
 * there, or only the question how far the copy is went wrong (review, 2026-12-23).
 */

const tokens: TokenSource = {
  graphToken: async () => ok(accessTokenUnsafe('basic-token')),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

const clock = (): { now: () => number; wait: (ms: number) => Promise<void> } => {
  let now = 0;
  return {
    now: () => now,
    wait: async (ms) => {
      now += ms;
    },
  };
};

const ACCEPTED = (): Response => new Response(null, { status: 202, headers: { location: 'https://contoso-my.sharepoint.com/_api/v2.0/monitor/1' } });
const refusal = (status: number, code: string): Response => Response.json({ error: { code, message: 'No.' } }, { status });

// The drive of the fake, with the real copy request of the write graph.
const copyWith = async (start: () => Response, monitor: () => Response): Promise<unknown> => {
  const fetchFn: FetchFn = async (url) => (url.startsWith('https://graph.microsoft.com/') ? start() : monitor());
  const graph: WriteGraph = { ...createDriveStoreFake().graph, postAndWait: createWriteGraph(tokens, fetchFn, clock()).postAndWait };
  return (await runWrite(graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }))['error'];
};

const HINT =
  'Microsoft accepted the request before this error, so all or a part of it can be there. Look with `list-folder-files` before you try again: a new try can make the same thing a second time.';

describe('a copy that fails after Microsoft accepted it', () => {
  it.each(['quotaLimitReached', 'nameAlreadyExists', 'notSupported'])('says to look first when the copy stops with %s', async (code) => {
    const stopped = (): Response => Response.json({ status: 'failed', error: { code, message: 'Stopped.' } }, { status: 202 });
    expect(await copyWith(ACCEPTED, stopped)).toEqual({ message: 'Stopped.', code, source: 'graph', hint: HINT });
  });

  it.each([
    [401, 'unauthenticated'],
    [404, 'itemNotFound'],
    [429, 'activityLimitReached'],
    [503, 'serviceNotAvailable'],
  ])('says the same when the question how far it is gets a %d', async (status, code) => {
    expect(await copyWith(ACCEPTED, () => refusal(status, code))).toEqual({ message: `${code}: No.`, code, source: 'graph', hint: HINT });
  });

  it('says the same when the question gets no answer, with no advice to try again', async () => {
    const down = (): Response => {
      throw new TypeError('fetch failed');
    };
    const error = await copyWith(ACCEPTED, down);
    expect(error).toMatchObject({ source: 'graph', hint: HINT });
    expect((error as { message: string }).message).not.toContain('retry once');
  });

  it('keeps the text of a copy that goes on, which says itself where to look', async () => {
    const error = await copyWith(ACCEPTED, () => Response.json({ status: 'inProgress' }, { status: 202 }));
    expect(error).toMatchObject({ code: 'long_action_still_running' });
    expect(error).not.toHaveProperty('hint');
  });
});

describe('a copy that Microsoft does not accept', () => {
  it.each([
    [403, 'accessDenied'],
    [507, 'quotaLimitReached'],
  ])('is a refusal, with no such advice (%d %s)', async (status, code) => {
    expect(await copyWith(() => refusal(status, code), ACCEPTED)).toEqual({ message: `${code}: No.`, code, source: 'graph' });
  });

  it('can be made all the same after a server error', async () => {
    const error = await copyWith(() => refusal(503, 'serviceNotAvailable'), ACCEPTED);
    expect((error as { hint: string }).hint).toStartWith('It is not known if Microsoft made the change.');
  });
});
