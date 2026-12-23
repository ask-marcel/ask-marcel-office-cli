import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import * as mine from './get-my-manager.ts';
import * as theirs from './get-user-manager.ts';

/*
 * "This person has no manager" is one exact answer of Graph. Any other error must stay an error: else a refused
 * read looks like an organisation chart with a hole in it.
 */

const NO_LINK = "Request_ResourceNotFound: Resource 'manager' does not exist or one of its queried reference-property objects are not present.";
const COMMANDS: ReadonlyArray<readonly [string, ReadCommand['execute'], Record<string, string>]> = [
  ['my manager', mine.execute, {}],
  ['the manager of a user', theirs.execute, { userId: 'bob@example.com' }],
];

const answer = async (execute: ReadCommand['execute'], params: Record<string, string>, error: GraphError): Promise<unknown> =>
  execute(fakeReadGraph({ get: async () => err(error) }), params);

describe('an error that is not "no manager set"', () => {
  it('stays an error when only its text is the same, and the status is not 404', async () => {
    const refused: GraphError = { type: 'api_error', status: 403, message: NO_LINK };
    for (const [name, execute, params] of COMMANDS) expect([name, await answer(execute, params, refused)]).toEqual([name, err(refused)]);
  });

  it('stays an error when it is no answer of Graph', async () => {
    const lost: GraphError = { type: 'network_error', message: NO_LINK };
    for (const [name, execute, params] of COMMANDS) expect([name, await answer(execute, params, lost)]).toEqual([name, err(lost)]);
  });

  it('stays an error for a 404 that names the manager and has a different code', async () => {
    const other: GraphError = { type: 'api_error', status: 404, message: "Request_BadRequest: Resource 'manager' cannot be read." };
    for (const [name, execute, params] of COMMANDS) expect([name, await answer(execute, params, other)]).toEqual([name, err(other)]);
  });
});

describe('a wrong option of my manager', () => {
  it('is refused before any request', async () => {
    let requests = 0;
    const graph = fakeReadGraph({
      get: async () => {
        requests += 1;
        return ok({});
      },
    });

    expect(await mine.execute(graph, { select: '' })).toMatchObject({ ok: false, error: { type: 'validation_error', message: expect.stringContaining('select') } });
    expect(requests).toBe(0);
  });
});
