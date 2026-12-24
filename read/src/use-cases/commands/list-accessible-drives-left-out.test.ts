import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { execute } from './list-accessible-drives.ts';

const refusal = (status: number): GraphError => ({ type: 'api_error', status, message: `refused with ${status}` });

type Answers = Readonly<Record<string, Result<unknown, GraphError> | ReadonlyArray<Result<unknown, GraphError>>>>;

const list = (...value: ReadonlyArray<unknown>): Result<unknown, GraphError> => ok({ value });

// Microsoft gives only the fields that `$select` names.
const selected = (path: string, answer: Result<unknown, GraphError>): Result<unknown, GraphError> => {
  const fields = /\$select=([^&]+)/.exec(path)?.[1]?.split(',');
  if (fields === undefined || !answer.ok) return answer;
  const { value } = answer.value as { readonly value: ReadonlyArray<object> };
  return list(...value.map((one) => Object.fromEntries(Object.entries(one).filter(([field]) => fields.includes(field)))));
};

// What a path answers, without what follows the `?`; a path that is not named holds an empty list. A path with
// several answers gives them in turn.
const answered = async (answers: Answers): Promise<Record<string, unknown>> => {
  const asked = new Map<string, number>();
  const graph = fakeReadGraph({
    get: async (path) => {
      const key = path.split('?')[0] ?? path;
      const answer = answers[key] ?? list();
      if ('ok' in answer) return selected(path, answer);
      const turn = asked.get(key) ?? 0;
      asked.set(key, turn + 1);
      return answer[turn] ?? list();
    },
    post: async () => list({ hitsContainers: [{ total: 1 }] }),
  });
  const result = await execute(graph, {});
  if (!result.ok) throw new Error('the command failed');
  return result.value as Record<string, unknown>;
};

const TEAM = { id: 't1', displayName: 'Offsite' };

describe('a place that list-accessible-drives could not read', () => {
  it('a team that refuses its library and its channels is named by its name, with the path, the way and the status', async () => {
    const answer = await answered({ '/me/joinedTeams': list(TEAM), '/groups/t1/drive': err(refusal(403)), '/teams/t1/channels': err(refusal(423)) });

    expect(answer['missing']).toEqual([
      { part: 'drive', reason: 'refused', name: 'Offsite', source: '/groups/t1/drive', foundBy: ['joinedTeam'], error: refusal(403) },
      { part: 'drive', reason: 'refused', name: 'Offsite', source: '/teams/t1/channels', foundBy: ['channel'], error: refusal(423) },
    ]);
    expect(answer['value']).toStrictEqual([]);
    expect(answer).not.toHaveProperty('partialErrors');
  });
});
