import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import { ok } from '../domain/result.ts';
import type { TeamsRegion } from '../domain/teams-region.ts';
import type { TokenSource } from '../use-cases/ports/token-source.ts';
import type { FetchFn } from './graph-request.ts';
import type { WaitClock } from './long-action.ts';
import { SYSTEM_CLOCK } from './long-action.ts';
import { createWriteGraph } from './write-graph.ts';

/*
 * A long action of Graph (the copy of a drive item): Graph accepts the POST
 * with 202 and a monitor URL in `Location`. The write graph polls that URL,
 * with no token (the URL is short-lived and unique to the caller), until the
 * action completes or fails, or until the deadline of 60 s.
 */

const tokens: TokenSource = {
  graphToken: async () => ok(accessTokenUnsafe('basic-token')),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

const MONITOR = 'https://contoso-my.sharepoint.com/_api/v2.0/monitor/4A3407B5';

type Sent = { readonly method: string; readonly url: string; readonly authorization: string | null };

// A Graph that accepts the POST with `accepted`, then answers each poll of the monitor with the next of `polls`.
const longAction = (sent: Sent[], accepted: Response, polls: ReadonlyArray<unknown>): FetchFn => {
  const left = [...polls];
  const fetchFn: FetchFn = async (url, init) => {
    sent.push({ method: init?.method ?? 'GET', url, authorization: new Headers(init?.headers).get('authorization') });
    if (url.startsWith('https://graph.microsoft.com/')) return accepted.clone();
    return Response.json(left.shift() ?? { status: 'inProgress' }, { status: 202 });
  };
  return fetchFn;
};

const acceptedAt = (location: string): Response => new Response(null, { status: 202, headers: { location } });

// A clock that moves forward by each wait, so the deadline comes with no real delay.
const fakeClock = (): WaitClock & { readonly waits: number[] } => {
  const waits: number[] = [];
  let now = 0;
  return {
    waits,
    now: () => now,
    wait: async (ms) => {
      waits.push(ms);
      now += ms;
    },
  };
};

const COPY = '/me/drive/items/file-budget/copy';

const BODY = { parentReference: { driveId: 'b!abc', id: 'folder-reports' }, name: 'budget.xlsx' };

describe('a long action that completes', () => {
  it('polls the monitor with no token until it completes, and gives the answer of the monitor', async () => {
    const sent: Sent[] = [];
    const clock = fakeClock();
    const done = { status: 'completed', resourceId: 'file-copy' };
    const graph = createWriteGraph(tokens, longAction(sent, acceptedAt(MONITOR), [{ status: 'inProgress', percentageComplete: 27.8 }, done]), clock);
    expect(await graph.postAndWait(COPY, BODY)).toEqual(ok(done));
    expect(sent).toEqual([
      { method: 'POST', url: `https://graph.microsoft.com/v1.0${COPY}`, authorization: 'Bearer basic-token' },
      { method: 'GET', url: MONITOR, authorization: null },
      { method: 'GET', url: MONITOR, authorization: null },
    ]);
    expect(clock.waits).toEqual([1000, 2000]);
  });
});

describe('a long action that does not complete', () => {
  it('gives the error of a monitor that failed, with its code', async () => {
    const failed = { status: 'failed', error: { code: 'nameAlreadyExists', message: 'Name already exists' } };
    const answer = await createWriteGraph(tokens, longAction([], acceptedAt(MONITOR), [failed]), fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toEqual({ ok: false, error: { type: 'api_error', status: 500, code: 'nameAlreadyExists', message: 'Name already exists' } });
  });

  it('stops at the deadline of 60 s with the code long_action_still_running and the monitor URL', async () => {
    const clock = fakeClock();
    const answer = await createWriteGraph(tokens, longAction([], acceptedAt(MONITOR), []), clock).postAndWait(COPY, BODY);
    expect(answer).toEqual({
      ok: false,
      error: {
        type: 'api_error',
        status: 504,
        code: 'long_action_still_running',
        message: `Graph did not complete the action in 60 s. It continues on the server. Its monitor is ${MONITOR}.`,
      },
    });
    expect(clock.waits).toEqual([1000, 2000, 4000, ...Array.from({ length: 10 }, () => 5000), 3000]);
  });

  it('refuses a monitor URL on a host that is not a Microsoft host, and does not call it', async () => {
    const sent: Sent[] = [];
    const answer = await createWriteGraph(tokens, longAction(sent, acceptedAt('https://evil.example.com/monitor/1'), []), fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toEqual({ ok: false, error: { type: 'network_error', message: 'The monitor URL host evil.example.com is not in the Microsoft allow-list.' } });
    expect(sent.map((call) => call.method)).toEqual(['POST']);
  });

  it('refuses an answer with no monitor URL', async () => {
    const answer = await createWriteGraph(tokens, longAction([], new Response(null, { status: 202 }), []), fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toEqual({ ok: false, error: { type: 'api_error', status: 502, message: 'Graph accepted the action but gave no monitor URL.' } });
  });

  it('gives the error of Graph when it refuses the POST', async () => {
    const refusal = Response.json({ error: { code: 'invalidRequest', message: 'Cannot copy the root folder.' } }, { status: 400 });
    const answer = await createWriteGraph(tokens, longAction([], refusal, []), fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toMatchObject({ ok: false, error: { type: 'api_error', status: 400, code: 'invalidRequest' } });
  });
});

// A Graph that accepts the POST with a monitor URL, and gives each poll of the monitor to `monitor`.
const monitoredBy = (monitor: FetchFn): FetchFn => {
  const fetchFn: FetchFn = async (url, init) => (url.startsWith('https://graph.microsoft.com/') ? acceptedAt(MONITOR) : monitor(url, init));
  return fetchFn;
};

describe('a monitor that does not answer as documented', () => {
  it('gives the error of a monitor that answers 404', async () => {
    const gone = monitoredBy(async () => Response.json({ error: { code: 'itemNotFound', message: 'The monitor is gone.' } }, { status: 404 }));
    expect(await createWriteGraph(tokens, gone, fakeClock()).postAndWait(COPY, BODY)).toMatchObject({ ok: false, error: { type: 'api_error', status: 404 } });
  });

  it('gives a network error that names the monitor when the poll throws', async () => {
    const down = monitoredBy(async () => {
      throw new TypeError('fetch failed');
    });
    const answer = await createWriteGraph(tokens, down, fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toMatchObject({ ok: false, error: { type: 'network_error' } });
    if (!answer.ok) expect(answer.error.message).toContain('(monitor)');
  });

  it('refuses a monitor URL that is not a URL, and does not call it', async () => {
    const sent: Sent[] = [];
    const answer = await createWriteGraph(tokens, longAction(sent, acceptedAt('not a url'), []), fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toEqual({ ok: false, error: { type: 'network_error', message: 'The monitor URL host not a url is not in the Microsoft allow-list.' } });
    expect(sent.map((call) => call.method)).toEqual(['POST']);
  });

  it('gives a failure with no code when the monitor failed with no error', async () => {
    const answer = await createWriteGraph(tokens, longAction([], acceptedAt(MONITOR), [{ status: 'failed' }]), fakeClock()).postAndWait(COPY, BODY);
    expect(answer).toEqual({ ok: false, error: { type: 'api_error', status: 500, message: 'Graph stopped the action with no reason.' } });
  });
});

describe('the clock of the poll', () => {
  it('tells the time of the system and waits for real', async () => {
    expect(Math.abs(SYSTEM_CLOCK.now() - Date.now())).toBeLessThan(1000);
    const start = Date.now();
    await SYSTEM_CLOCK.wait(1);
    expect(Date.now()).toBeGreaterThanOrEqual(start);
  });
});
