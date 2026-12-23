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
const siteUrl = (n: number): string => `https://contoso.sharepoint.com/sites/s${n}`;
const total = (value: unknown): Result<unknown, GraphError> => ok({ value: [{ hitsContainers: [{ total: value }] }] });

type Query = {
  readonly requests: ReadonlyArray<{
    readonly entityTypes: ReadonlyArray<string>;
    readonly query: { readonly queryString: string };
  }>;
};

// `size` drives (or sites); every search for a number of files is answered by `count`, which gets its query.
const answerFor = async (
  name: string,
  size: number,
  count: (query: string) => Result<unknown, GraphError> | Promise<Result<unknown, GraphError>>,
  countFiles: string
): Promise<Record<string, unknown>> => {
  const rows = Array.from({ length: size }, (_, n) => ({
    id: `r${n}`,
    name: `R${n}`,
    webUrl: siteUrl(n),
  }));
  const graph = fakeReadGraph({
    get: async (path) => (path === '/me/drives' ? ok({ value: rows }) : ok({ value: [] })),
    post: async (_path, body) => {
      const request = (body as Query).requests[0];
      if (request?.entityTypes[0] === 'site')
        return ok({
          value: [
            {
              hitsContainers: [
                {
                  hits: rows.map((resource) => ({ resource })),
                  moreResultsAvailable: false,
                },
              ],
            },
          ],
        });
      return count(request?.query.queryString ?? '');
    },
  });
  const result = await commands[name]?.execute(graph, { countFiles });
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Record<string, unknown>;
};

const LISTS = ['list-accessible-drives', 'search-all-accessible-sites'];

describe('naming a number of files that the search did not give', () => {
  it('a refused estimate is given with the name of the field, and an answer that holds no number is not a refusal', async () => {
    for (const name of LISTS) {
      const refused = await answerFor(name, 1, () => err(BUSY), 'false');

      expect(refused['missing']).toEqual([{ part: 'value', reason: 'refused', name: 'fileEstimate', error: BUSY }]);
      expect(refused).not.toHaveProperty('fileEstimate');
      expect(await answerFor(name, 1, () => total('many'), 'false')).not.toHaveProperty('missing');
    }
  });

  it('the estimate counts every file, and not those of one search', async () => {
    const all = (query: string): Result<unknown, GraphError> => total(query === '*' ? 9 : 1);
    for (const name of LISTS) expect((await answerFor(name, 1, all, 'true'))['fileEstimate']).toBe(9);
  });

  it('nothing is missing when every number came, zero too', async () => {
    for (const name of LISTS) expect(await answerFor(name, 2, () => total(0), 'true')).not.toHaveProperty('missing');
  });

  it('each refused count is given with the address of its row, in the order of the rows and not of the answers', async () => {
    const count = async (query: string): Promise<Result<unknown, GraphError>> => {
      if (query.includes('/s0')) await Bun.sleep(5);
      return query.includes('/s0') || query.includes('/s2') ? err(BUSY) : total(7);
    };
    for (const name of LISTS) {
      expect((await answerFor(name, 3, count, 'true'))['missing']).toEqual([
        {
          part: 'file-count',
          reason: 'refused',
          name: siteUrl(0),
          error: BUSY,
        },
        {
          part: 'file-count',
          reason: 'refused',
          name: siteUrl(2),
          error: BUSY,
        },
      ]);
    }
  });

  it('the rows after the first 200 are given as a number, and 200 rows are whole', async () => {
    for (const name of LISTS) {
      expect((await answerFor(name, 203, () => total(7), 'true'))['missing']).toEqual([{ part: 'file-count', reason: 'limit', count: 3, read: 200 }]);
      expect(await answerFor(name, 200, () => total(7), 'true')).not.toHaveProperty('missing');
    }
  });
});
