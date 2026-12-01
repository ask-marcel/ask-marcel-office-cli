import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { TeamsRegion } from '@ask-marcel/office-core/domain/teams-region.ts';
import type { TokenSource } from '@ask-marcel/office-core/use-cases/ports/token-source.ts';
import type { FetchFn, GraphError } from '../../infra/graph-client.ts';
import { createTokenSourceGraphClient } from '../../infra/graph-client.ts';
import { commands } from '../../composition/read-commands.ts';

/*
 * A `.json` file in OneDrive or SharePoint downloads as each other file does.
 * Before, the download CDN answered `application/json`, the client parsed the
 * bytes of the file as a Graph answer, and the command failed with "unexpected
 * envelope" and a status of 500.
 */

const tokens: TokenSource = {
  graphToken: async (tier) => ok(accessTokenUnsafe(`${tier}-token`)),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

const ITEM = 'https://graph.microsoft.com/v1.0/drives/d1/items/i1';
const CDN = 'https://contoso.sharepoint.com/cdn/settings.json';
const STEPS = Array.from({ length: 40 }, (_, i) => `"step-${i}"`).join(', ');
const SETTINGS = `{\n  "name": "settings",\n  "title": "Café",\n  "steps": [${STEPS}]\n}\n`;
const SIZE = new TextEncoder().encode(SETTINGS).byteLength;

// Graph answers the metadata read, then redirects the content read to the CDN,
// which answers the bytes of the file with the content type of a JSON file.
const jsonFileInDrive = (requested: string[]): FetchFn => {
  const fetchFn: FetchFn = async (url) => {
    requested.push(url);
    if (url === ITEM) return Response.json({ name: 'settings.json', size: SIZE });
    if (url.startsWith(`${ITEM}/content`)) return new Response(null, { status: 302, headers: { location: CDN } });
    if (url === CDN) return new Response(SETTINGS, { headers: { 'content-type': 'application/json' } });
    throw new Error(`unexpected request ${url}`);
  };
  return fetchFn;
};

const run = async (name: string, requested: string[]): Promise<Result<unknown, GraphError>> => {
  const command = commands[name];
  if (!command) throw new Error(`${name} is not registered`);
  return command.execute(createTokenSourceGraphClient(tokens, jsonFileInDrive(requested)), { driveId: 'd1', itemId: 'i1' });
};

describe('a `.json` file in a drive', () => {
  it('downloads as its text, with its size in bytes, through the redirect to the CDN', async () => {
    const requested: string[] = [];
    expect(await run('download-drive-item-content', requested)).toEqual(ok({ contentType: 'text/plain', size: SIZE, text: SETTINGS }));
    expect(requested).toEqual([ITEM, `${ITEM}/content`, CDN]);
  });

  it('converts to markdown as its text, with no change', async () => {
    const result = await run('download-drive-item-as-markdown', []);
    expect(result).toMatchObject({ ok: true, value: { text: SETTINGS } });
  });
});
