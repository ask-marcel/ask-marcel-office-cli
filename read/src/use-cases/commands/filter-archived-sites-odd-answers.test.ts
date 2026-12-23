import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { filterOutArchivedSites } from './filter-archived-sites.ts';

const TEAM = { id: 's1', webUrl: 'https://contoso.sharepoint.com/sites/Team' };

// The sites that are left when each look at a site gives `body`, and the addresses of the looks.
const left = async (sites: ReadonlyArray<unknown>, body: unknown): Promise<{ readonly value: ReadonlyArray<unknown>; readonly looks: number }> => {
  let looks = 0;
  const graph = fakeReadGraph({
    get: async () => {
      looks += 1;
      return ok(body);
    },
  });
  const { value } = await filterOutArchivedSites(graph, sites);
  return { value, looks };
};

describe('an entry of the list that is no full site', () => {
  it('stays as it is when it is null, never an empty site', async () => {
    expect(await left([null], TEAM)).toEqual({ value: [null], looks: 0 });
  });

  it('is not looked up by an id that is no text', async () => {
    expect(await left([{ id: 42, displayName: 'Odd' }], TEAM)).toEqual({ value: [{ id: 42, displayName: 'Odd' }], looks: 0 });
  });
});

describe('the size of a site', () => {
  it('is given only when Graph gives a number', async () => {
    for (const drive of [{}, { quota: {} }, { quota: { used: '9000' } }, { quota: { used: null } }]) {
      expect([drive, await left([TEAM], { ...TEAM, drive })]).toEqual([drive, { value: [TEAM], looks: 1 }]);
    }
    expect(await left([TEAM], { ...TEAM, drive: { quota: { used: 0 } } })).toEqual({ value: [{ ...TEAM, size: 0 }], looks: 1 });
  });
});
