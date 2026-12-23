import { expect, it } from 'bun:test';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import { ok } from '../domain/result.ts';
import type { TeamsRegion } from '../domain/teams-region.ts';
import { writeGraphOf } from '../use-cases/commands/command-graph.ts';
import type { TokenSource } from '../use-cases/ports/token-source.ts';
import { createWriteGraph } from './write-graph.ts';

const tokens: TokenSource = {
  graphToken: async () => ok(accessTokenUnsafe('basic-token')),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

// The writes of a command go through its own view of the graph, so the signal must pass that too.
it.each([
  ['tells its caller one time that Graph accepted the action, also when no monitor comes', 202, 1],
  ['does not say so when Graph refuses the action', 403, 0],
])('a long action %s', async (_what, status, expected) => {
  let accepted = 0;
  const graph = writeGraphOf(createWriteGraph(tokens, async () => new Response(null, { status })));
  const answer = await graph.postAndWait('/me/drive/items/file-1/copy', {}, { onAccepted: () => (accepted += 1) });
  expect(answer.ok).toBe(false);
  expect(accepted).toBe(expected);
});
