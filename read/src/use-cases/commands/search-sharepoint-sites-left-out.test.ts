import { describe, expect, it } from 'bun:test';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { execute } from './search-sharepoint-sites-by-name.ts';

const TEAM = { id: 'team', webUrl: 'https://contoso.sharepoint.com/sites/Team' };
const GONE = { id: 'gone', webUrl: 'https://contoso.sharepoint.com/sites/Gone' };
const SYSTEM = { id: 'system', webUrl: 'https://contoso.sharepoint.com/sites/X/_layouts/15/viewlsts.aspx' };

const search = async (body: unknown): Promise<Result<unknown, unknown>> => {
  const graph = fakeReadGraph({
    get: async (path) => {
      if (path.startsWith('/sites?search=')) return ok(body);
      return path.startsWith('/sites/gone') ? err({ type: 'api_error', status: 404, message: 'itemNotFound' }) : ok(TEAM);
    },
  });
  return execute(graph, { query: 'team' });
};

describe('the sites that a search leaves out', () => {
  it('are counted by their reason, so that the reader knows the list is shorter', async () => {
    expect(await search({ value: [TEAM, GONE, SYSTEM] })).toEqual({ ok: true, value: { value: [TEAM], nonNavigableExcluded: 1, notFoundExcluded: 1 } });
  });

  it('are not named when there are none', async () => {
    const found = await search({ value: [TEAM] });

    expect(found.ok && Object.keys(found.value as object)).toEqual(['value']);
  });
});

describe('an answer of the search with no list', () => {
  it('gives an empty list', async () => {
    for (const body of [null, {}, { value: 'none' }]) expect(await search(body)).toEqual({ ok: true, value: { value: [] } });
  });
});
