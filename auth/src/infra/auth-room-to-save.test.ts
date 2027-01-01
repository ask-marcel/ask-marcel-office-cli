import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createAuthManagerFromApi } from './auth-browser.ts';
import { createAuthLadder } from './auth.ts';
import type { BothTokensResult, BrowserAuth } from './browser-auth.ts';
import type { TokenCacheLock } from './token-cache-lock.ts';

// Microsoft takes a refresh token one time and gives a new one. On a full disk the
// new one was lost, and the sign-in with it. So room is held before Microsoft is asked.

const CACHE_PATH = '/virtual/token-cache.json';
const HOST = sharePointHostUnsafe('contoso.sharepoint.com');
const PARTNER = tenantIdUnsafe('aaaaaaaa-1111-2222-3333-444444444444');
const FULL = err({ type: 'io_failed' as const, message: 'ENOSPC: no space left on device' });
const OLD = JSON.stringify({ access_token: 'expired', expires_on: 0, refresh_token: 'the-old-key', chatsvcagg_region: 'emea' });

const jwt = (aud: string): AccessToken => {
  const part = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url');
  return accessTokenUnsafe(`${part({ alg: 'RS256' })}.${part({ aud, exp: Math.floor(Date.now() / 1000) + 3600, oid: 'robin', tid: 'tenant-1' })}.sig`);
};
const GRAPH = jwt('https://graph.microsoft.com');

type World = {
  readonly fs: FileSystemFake;
  readonly steps: string[];
  readonly rooms: Array<readonly [string, number, number]>;
  readonly lock: TokenCacheLock;
  readonly temps: Array<readonly [string, number | undefined]>;
};
type Disk = { readonly noRoom?: boolean; readonly fullForSaves?: boolean };

// A disk that writes down each step. With `fullForSaves`, only the held room can save.
const worldOf = ({ noRoom = false, fullForSaves = false }: Disk = {}): World => {
  const inner = createFileSystemFake();
  inner.seed(CACHE_PATH, OLD);
  const temps: Array<readonly [string, number | undefined]> = [];
  const steps: string[] = [];
  const rooms: Array<readonly [string, number, number]> = [];
  const fs: FileSystemFake = {
    ...inner,
    deleteLeftTemps: async (path, olderThanMs) => {
      temps.push([path, olderThanMs]);
    },
    writeTextAtomic: async (path, content, mode) => {
      steps.push('save');
      return fullForSaves ? FULL : inner.writeTextAtomic(path, content, mode);
    },
    holdRoom: async (path, bytes, mode) => {
      rooms.push([path, bytes, mode]);
      steps.push('hold');
      if (noRoom) return FULL;
      const release = async (): Promise<void> => {
        steps.push('release');
      };
      const save = async (content: string): ReturnType<FileSystemFake['writeTextAtomic']> => {
        steps.push('save in the room');
        return inner.writeTextAtomic(path, content, mode);
      };
      return ok({ save, release });
    },
  };
  const lock: TokenCacheLock = {
    withLock: async (_purpose, _wait, task) => {
      steps.push('lock');
      const done = await task();
      steps.push('unlock');
      return ok(done);
    },
  };
  return { fs, steps, rooms, lock, temps };
};

type Ladder = ReturnType<typeof createAuthLadder>;
const ladderOn = ({ fs, steps, lock }: World, answer: Response): Ladder =>
  createAuthLadder({
    cachePath: CACHE_PATH,
    browserProfileDir: '/virtual/profile',
    logger: createLoggerFake(),
    fs,
    lock,
    interactive: false,
    fetchFn: async () => {
      steps.push('Microsoft');
      return answer;
    },
  });
const giving = (token: string): Response => Response.json({ access_token: token, expires_in: 3600, refresh_token: 'the-new-key' });
const cacheOf = ({ fs }: World): Record<string, unknown> => JSON.parse(fs.snapshot(CACHE_PATH) ?? '{}');

const TIERS: ReadonlyArray<readonly [string, (ladder: Ladder) => ReturnType<Ladder['getAccessToken']>, string]> = [
  ['basic', async (ladder) => ladder.getAccessToken(), GRAPH],
  ['Teams chat', async (ladder) => ladder.getChatsvcaggAccessToken(), GRAPH],
  ['Teams chat history', async (ladder) => ladder.getIc3AccessToken(), GRAPH],
  ['guest', async (ladder) => ladder.getGuestAccessToken(PARTNER), GRAPH],
  ['SharePoint', async (ladder) => ladder.issueToken({ tier: 'sharepoint', host: HOST }), jwt(`https://${HOST}`)],
];

describe.each(TIERS)('a renewal of the %s token', (_name, ask, token) => {
  it('asks Microsoft nothing when there is no room to save the answer, and keeps the sign-in', async () => {
    const world = worldOf({ noRoom: true });
    const message = 'the token cache could not be saved (ENOSPC: no space left on device), so Microsoft was not asked for a new token. The sign-in stays as it was.';
    expect(await ask(ladderOn(world, giving(token)))).toEqual(err({ type: 'auth_failed', message, code: 'token_cache_unwritable' }));
    expect(world.steps).toEqual(['lock', 'hold', 'unlock']);
    expect(world.fs.snapshot(CACHE_PATH)).toBe(OLD);
  });

  it('saves the new key in the held room when the disk is full by then', async () => {
    const world = worldOf({ fullForSaves: true });
    expect(await ask(ladderOn(world, giving(token)))).toEqual(ok(accessTokenUnsafe(token)));
    expect(cacheOf(world)['refresh_token']).toBe('the-new-key');
    expect(world.steps.slice(0, 5)).toEqual(['lock', 'hold', 'Microsoft', 'save', 'save in the room']);
  });

  it('holds the room before it asks, and gives it back before the lock ends', async () => {
    const world = worldOf();
    expect((await ask(ladderOn(world, giving(token)))).ok).toBe(true);
    expect(world.steps.slice(0, 3)).toEqual(['lock', 'hold', 'Microsoft']);
    expect(world.steps.slice(-2)).toEqual(['release', 'unlock']);
    expect(world.steps).not.toContain('save in the room');
  });

  it('gives the room back when Microsoft refuses', async () => {
    const world = worldOf();
    expect((await ask(ladderOn(world, Response.json({ error: 'invalid_grant' }, { status: 400 })))).ok).toBe(false);
    expect(world.steps).toEqual(['lock', 'hold', 'Microsoft', 'release', 'unlock']);
  });
});

describe('the held room', () => {
  it('is 64 KB larger than the saved sign-in, beside it, and for its owner only', async () => {
    const world = worldOf();
    await ladderOn(world, giving(GRAPH)).getAccessToken();
    expect(world.rooms).toEqual([[CACHE_PATH, OLD.length + 65_536, 0o600]]);
  });

  it('is not asked for a token that is still good', async () => {
    const world = worldOf({ noRoom: true });
    world.fs.seed(CACHE_PATH, JSON.stringify({ access_token: GRAPH, expires_on: 0, refresh_token: 'the-old-key' }));
    expect(await ladderOn(world, giving(GRAPH)).getAccessToken()).toEqual(ok(GRAPH));
    expect(world.steps).toEqual([]);
  });

  it('is given back one time', async () => {
    const world = worldOf();
    const ladder = ladderOn(world, giving(GRAPH));
    await ladder.getAccessToken();
    await ladder.logout();
    expect(world.steps.filter((step) => step === 'release')).toHaveLength(1);
  });
});

const captured: BothTokensResult = {
  teams: { accessToken: GRAPH, refreshToken: 'the-new-key' },
  elevated: { ok: false, reason: 'sso_timeout' },
  chatsvcagg: { ok: false, reason: 'sso_timeout' },
  ic3: { ok: false, reason: 'sso_timeout' },
};
const managerOn = ({ fs, steps, lock }: World): ReturnType<typeof createAuthManagerFromApi> => {
  const browser = {
    acquireBothTokens: async () => {
      steps.push('browser');
      return captured;
    },
    close: async () => undefined,
  } as unknown as BrowserAuth;
  const fetchFn = async (url: string): Promise<Response> =>
    url.includes('/.well-known/') ? Response.json({ issuer: 'https://login.microsoftonline.com/{tenantid}/v2.0' }) : Response.json({ error: 'invalid_grant' }, { status: 400 });
  return createAuthManagerFromApi(browser, CACHE_PATH, '/virtual/profile', createLoggerFake(), fs, true, undefined, true, true, fetchFn, lock);
};

describe('the temp files that a killed process left', () => {
  it('go away before a renewal when they are older than the longest lock, 7 minutes', async () => {
    const world = worldOf();
    await ladderOn(world, giving(GRAPH)).getAccessToken();
    expect(world.temps).toEqual([[CACHE_PATH, 420_000]]);
  });

  it('go away at a logout, whatever their age', async () => {
    const world = worldOf();
    await ladderOn(world, giving(GRAPH)).logout();
    expect(world.temps).toEqual([[CACHE_PATH, undefined]]);
  });
});

it('says that Microsoft was not asked when a full disk stops the lock', async () => {
  const world = worldOf();
  const lock: TokenCacheLock = { withLock: async () => err({ type: 'lock_failed', message: 'ENOSPC' }) };
  const message = 'the token-cache lock could not be taken (ENOSPC), so Microsoft was not asked for a new token. The sign-in stays as it was.';
  expect(await ladderOn({ ...world, lock }, giving(GRAPH)).getAccessToken()).toEqual(err({ type: 'auth_failed', message, code: 'token_cache_unwritable' }));
  expect(world.steps).toEqual([]);
});

describe('a sign-in with the browser on a full disk', () => {
  it('opens no window, and keeps the old sign-in', async () => {
    const world = worldOf({ noRoom: true });
    expect(await managerOn(world).getAccessToken({ force: true })).toMatchObject({ ok: false, error: { code: 'token_cache_unwritable' } });
    expect(world.steps).not.toContain('browser');
    expect(world.fs.snapshot(CACHE_PATH)).toBe(OLD);
  });

  it('opens no window in the background, and counts no failed try', async () => {
    const world = worldOf({ noRoom: true });
    const tried = await managerOn(world).keepAlive?.signInSilently({ judged: undefined, pauseAfter: () => undefined });
    expect(tried).toMatchObject({ ok: false, error: { code: 'token_cache_unwritable' } });
    expect(world.steps).toEqual(['lock', 'hold', 'unlock']);
    expect(world.fs.snapshot(CACHE_PATH)).toBe(OLD);
  });

  it('does not use the room for the pause mark, and opens no window when that mark cannot be saved', async () => {
    const world = worldOf({ fullForSaves: true });
    const tried = await managerOn(world).keepAlive?.signInSilently({ judged: undefined, pauseAfter: () => undefined });
    expect(tried).toMatchObject({ ok: false, error: { code: 'token_cache_unwritable' } });
    expect(world.steps).toEqual(['lock', 'hold', 'save', 'release', 'unlock']);
  });

  it('saves the new sign-in in the held room', async () => {
    const world = worldOf({ fullForSaves: true });
    expect(await managerOn(world).getAccessToken({ force: true })).toEqual(ok(GRAPH));
    expect(cacheOf(world)['refresh_token']).toBe('the-new-key');
  });
});
