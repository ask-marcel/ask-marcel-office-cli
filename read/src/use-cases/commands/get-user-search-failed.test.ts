import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { execute } from './get-user.ts';

/*
 * `get-user` with a mail address makes two requests. "Not found" is the answer
 * only when both were answered: a caller takes a person off its list on it.
 */

type Answer = Result<unknown, GraphError>;

const NOT_FOUND = err({ type: 'api_error', status: 404, code: 'Request_ResourceNotFound', message: 'Resource does not exist' } as const);
const isSearch = (path: string): boolean => path.includes('$filter=mail eq');

const lookUp = async (search: Answer, elevated: Answer = NOT_FOUND): Promise<Answer> => {
  const graph = fakeGraphClient({ get: async (path) => (isSearch(path) ? search : NOT_FOUND), getElevated: async () => elevated });
  return execute(graph, { userId: 'robin@example.com' });
};

describe('get-user when only the search by mail address fails', () => {
  it('gives the error of the search with its own code and status', async () => {
    const busy: GraphError = { type: 'api_error', status: 429, code: 'TooManyRequests', message: 'Try again later.' };
    const gone: GraphError = { type: 'network_error', message: 'The answer was lost.' };
    const signedOut: GraphError = { type: 'auth_failed', message: 'Sign in again.' };
    for (const error of [busy, { ...busy, status: 503, code: 'ServiceUnavailable' }, gone, signedOut]) expect(await lookUp(err(error))).toEqual(err(error));
  });

  it('gives the error of the elevated search when the basic one is forbidden', async () => {
    const forbidden: GraphError = { type: 'api_error', status: 403, message: 'No.' };
    const cold: GraphError = { type: 'auth_failed', message: 'No elevated token.' };
    expect(await lookUp(err(forbidden), err(cold))).toEqual(err(cold));
  });

  it('asks the elevated token only after a 403, as before', async () => {
    const elevatedPaths = async (status: number): Promise<ReadonlyArray<string>> => {
      const paths: string[] = [];
      const graph = fakeGraphClient({
        get: async (path) => (isSearch(path) ? err({ type: 'api_error', status, message: 'No.' } as const) : NOT_FOUND),
        getElevated: async (path) => {
          paths.push(path);
          return err({ type: 'auth_failed', message: 'No elevated token.' } as const);
        },
      });
      await execute(graph, { userId: 'robin@example.com' });
      return paths;
    };
    for (const status of [401, 404, 429, 500, 503]) expect(await elevatedPaths(status)).toEqual([]);
    expect(await elevatedPaths(403)).toEqual([expect.stringContaining('$filter=mail eq')]);
  });

  it('does not say "not found" when the answer of the search is not a list', async () => {
    const message = 'The search for the mail address came back in an unreadable shape, so it is not known if the person is there. Run the command again.';
    for (const answer of [{}, { value: 'x' }]) expect(await lookUp(ok(answer))).toEqual(err({ type: 'validation_error', code: 'user_search_unreadable', message }));
  });

  it('says "not found" when both requests answered and nobody is there', async () => {
    expect(await lookUp(ok({ value: [] }))).toEqual(NOT_FOUND);
  });
});
