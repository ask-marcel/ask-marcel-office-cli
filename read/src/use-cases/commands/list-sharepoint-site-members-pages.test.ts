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
const OWNERS = '/groups/g1/owners';
const MEMBERS = '/groups/g1/members';
const GRANTS = '/drives/d1/root/permissions';

type Pages = { readonly last?: number; readonly refused?: number };
type Site = {
  readonly group?: boolean;
  readonly owners?: Pages;
  readonly members?: Pages;
  readonly grants?: Pages;
};

const person = (page: number): Record<string, unknown> => ({
  id: `u${page}`,
  displayName: `Person ${page}`,
});
const grant = (page: number): Record<string, unknown> => ({
  roles: ['read'],
  grantedToV2: { siteGroup: { displayName: `Readers ${page}` } },
});

// Page `n` of a list holds one entry; `last` ends the list, `refused` is answered with an error.
const pageOf = (path: string, list: string, pages: Pages, entry: (page: number) => unknown): Result<unknown, GraphError> => {
  const page = Number(path.split('$skiptoken=')[1] ?? '1');
  if (page === pages.refused) return err(BUSY);
  const next =
    page === (pages.last ?? 1)
      ? {}
      : {
          '@odata.nextLink': `https://graph.microsoft.com/v1.0${list}?$skiptoken=${page + 1}`,
        };
  return ok({ value: [entry(page)], ...next });
};

type Answer = {
  readonly owners: ReadonlyArray<unknown>;
  readonly members: ReadonlyArray<unknown>;
  readonly sharePointGroups: ReadonlyArray<unknown>;
  readonly note: string;
  readonly missing?: unknown;
};

const answerFor = async (site: Site): Promise<Answer> => {
  const graph = fakeReadGraph({
    get: async (path) => {
      if (path.startsWith(OWNERS)) return pageOf(path, OWNERS, site.owners ?? {}, person);
      if (path.startsWith(MEMBERS)) return pageOf(path, MEMBERS, site.members ?? {}, person);
      if (path.startsWith(GRANTS)) return pageOf(path, GRANTS, site.grants ?? {}, grant);
      return ok({
        id: 'd1',
        ...(site.group === false ? {} : { owner: { group: { id: 'g1' } } }),
      });
    },
  });
  const result = await commands['list-sharepoint-site-members']?.execute(graph, { siteId: 's1' });
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Answer;
};

describe('reading every page of who can open a site', () => {
  it('the owners and the grants come from every page, in order, and then nothing is missing', async () => {
    const answer = await answerFor({
      owners: { last: 3 },
      grants: { last: 2 },
    });

    expect(answer.owners).toEqual([person(1), person(2), person(3)]);
    expect(answer.sharePointGroups).toEqual([
      { name: 'Readers 1', roles: ['read'] },
      { name: 'Readers 2', roles: ['read'] },
    ]);
    expect(answer).not.toHaveProperty('missing');
  });

  it('a refused later page is named with its error and the number that came, and what came stays', async () => {
    const answer = await answerFor({
      owners: { last: 4, refused: 3 },
      grants: { last: 3, refused: 2 },
    });

    expect(answer.owners).toHaveLength(2);
    expect(answer.sharePointGroups).toHaveLength(1);
    expect(answer.missing).toEqual([
      { part: 'grants', reason: 'refused', read: 1, error: BUSY },
      { part: 'owners', reason: 'refused', read: 2, error: BUSY },
    ]);
  });

  it('a site with no group names its refused grants too', async () => {
    expect((await answerFor({ group: false, grants: { last: 3, refused: 3 } })).missing).toEqual([{ part: 'grants', reason: 'refused', read: 2, error: BUSY }]);
    expect(await answerFor({ group: false })).not.toHaveProperty('missing');
  });

  it('a list that never ends is cut after 100 pages, and says so', async () => {
    const answer = await answerFor({
      owners: { last: 101 },
      grants: { last: 100 },
    });

    expect(answer.owners).toHaveLength(100);
    expect(answer.sharePointGroups).toHaveLength(100);
    expect(answer.missing).toEqual([{ part: 'owners', reason: 'limit', read: 100 }]);
  });

  it('the members after the first page are named in the field as they are in the note', async () => {
    const answer = await answerFor({ members: { last: 2 } });

    expect(answer.members).toEqual([person(1)]);
    expect(answer.note).toContain('more than 999 members');
    expect(answer.missing).toEqual([{ part: 'members', reason: 'limit', read: 1 }]);
  });
});
