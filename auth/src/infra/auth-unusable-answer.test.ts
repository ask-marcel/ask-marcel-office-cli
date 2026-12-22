import { describe, expect, it } from 'bun:test';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createAuthLadder } from './auth.ts';

// Entra takes a refresh token one time and gives a new one with each answer. So
// the new one is saved also when the access token next to it is unusable:
// without it, the cache holds a used-up refresh token, and the next command
// ends in a new sign-in.

const CACHE_PATH = '/virtual/token-cache.json';
const PARTNER = tenantIdUnsafe('aaaaaaaa-1111-2222-3333-444444444444');

type Ladder = ReturnType<typeof createAuthLadder>;
type Session = { readonly ladder: Ladder; readonly cache: () => Record<string, unknown> };

// A session whose tokens are all expired, and a token endpoint that answers 200
// with an access token that is no token, next to a new refresh token.
const unusableAnswers = (saves: Partial<FileSystemFake> = {}): Session => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: 'expired', expires_on: 0, refresh_token: 'the-refresh-token', chatsvcagg_region: 'emea' }));
  const ladder = createAuthLadder({
    cachePath: CACHE_PATH,
    browserProfileDir: '/virtual/profile',
    logger: createLoggerFake(),
    fs: { ...fs, ...saves },
    interactive: false,
    fetchFn: async () => new Response(JSON.stringify({ access_token: 'not a token', expires_in: 3600, refresh_token: 'rotated' })),
  });
  return { ladder, cache: () => JSON.parse(fs.snapshot(CACHE_PATH) ?? '{}') as Record<string, unknown> };
};

const RUNGS: ReadonlyArray<{ readonly name: string; readonly ask: (ladder: Ladder) => Promise<{ readonly ok: boolean }>; readonly entry: string }> = [
  { name: 'Teams chat', ask: async (ladder) => ladder.getChatsvcaggAccessToken(), entry: 'chatsvcagg_access_token' },
  { name: 'Teams chat history', ask: async (ladder) => ladder.getIc3AccessToken(), entry: 'ic3_access_token' },
  { name: 'guest', ask: async (ladder) => ladder.getGuestAccessToken(PARTNER), entry: 'guest_tokens' },
  { name: 'basic', ask: async (ladder) => ladder.getAccessToken(), entry: 'none' },
];

describe('an answer of Entra whose access token is unusable', () => {
  for (const { name, ask, entry } of RUNGS) {
    it(`keeps the new refresh token of a ${name} redemption, and does not keep the unusable token`, async () => {
      const { ladder, cache } = unusableAnswers();
      expect((await ask(ladder)).ok).toBe(false);
      expect(cache()['refresh_token']).toBe('rotated');
      expect(cache()[entry]).toBeUndefined();
      expect(JSON.stringify(cache())).not.toContain('not a token');
    });

    it(`reports a cache that cannot be saved as the cause of a failed ${name} redemption`, async () => {
      const { ladder } = unusableAnswers({ writeTextAtomic: async () => err({ type: 'io_failed', message: 'read-only' }) });
      expect(await ask(ladder)).toMatchObject({ ok: false, error: { code: 'token_cache_unwritable' } });
    });
  }
});
