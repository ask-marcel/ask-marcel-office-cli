import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { execute } from './list-accessible-drives.ts';

const refusal = (status: number): GraphError => ({ type: 'api_error', status, message: `refused with ${status}` });

type Answers = Readonly<Record<string, Result<unknown, GraphError> | ReadonlyArray<Result<unknown, GraphError>>>>;

const list = (...value: ReadonlyArray<unknown>): Result<unknown, GraphError> => ok({ value });
const library = (id: string, site: string): unknown => ({
  id,
  name: 'Documents',
  driveType: 'documentLibrary',
  webUrl: `https://contoso.sharepoint.com/sites/${site}/Shared%20Documents`,
});
const remote = (driveId: string, webUrl?: string): unknown => ({ remoteItem: { ...(webUrl === undefined ? {} : { webUrl }), parentReference: { driveId } } });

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

  it('a group says each way it was found, and one with no name is named by the path', async () => {
    const answer = await answered({
      '/me/joinedTeams': list({ id: 't1' }),
      '/me/memberOf/microsoft.graph.group': list({ id: 't1', groupTypes: ['Unified'] }, { id: 'g2', displayName: 'Finance', groupTypes: ['Unified'] }),
      '/groups/t1/drive': err(refusal(403)),
      '/groups/g2/drive': err(refusal(400)),
    });

    expect(answer['missing']).toEqual([
      { part: 'drive', reason: 'refused', name: '/groups/t1/drive', source: '/groups/t1/drive', foundBy: ['joinedTeam', 'memberOfGroup'], error: refusal(403) },
      { part: 'drive', reason: 'refused', name: 'Finance', source: '/groups/g2/drive', foundBy: ['memberOfGroup'], error: refusal(400) },
    ]);
  });

  it('a private channel is named with its team, when its folder is refused and when its library is', async () => {
    const answer = await answered({
      '/me/joinedTeams': list(TEAM, { id: 't2' }),
      '/teams/t1/channels': list(
        { id: 'c1', displayName: 'Board', membershipType: 'private' },
        { id: 'c2', displayName: 'Venues', membershipType: 'shared' },
        { id: 'c4', displayName: '', membershipType: 'private' }
      ),
      '/teams/t2/channels': list({ id: 'c3', displayName: 'Budget', membershipType: 'private' }),
      '/teams/t1/channels/c1/filesFolder': err(refusal(403)),
      '/teams/t1/channels/c2/filesFolder': ok({ parentReference: { driveId: 'd2' } }),
      '/teams/t1/channels/c4/filesFolder': err(refusal(403)),
      '/teams/t2/channels/c3/filesFolder': err(refusal(403)),
      '/drives/d2': err(refusal(423)),
    });

    expect(answer['missing']).toEqual([
      { part: 'drive', reason: 'refused', name: 'Offsite / Board', source: '/teams/t1/channels/c1/filesFolder', foundBy: ['channel'], error: refusal(403) },
      { part: 'drive', reason: 'refused', name: 'Offsite', source: '/teams/t1/channels/c4/filesFolder', foundBy: ['channel'], error: refusal(403) },
      { part: 'drive', reason: 'refused', name: 'Budget', source: '/teams/t2/channels/c3/filesFolder', foundBy: ['channel'], error: refusal(403) },
      { part: 'drive', reason: 'refused', name: 'Offsite / Venues', source: '/drives/d2', foundBy: ['channel'], error: refusal(423) },
    ]);
  });

  it('a shared or a recently used library is named by the address of the item that led to it', async () => {
    const [plan, menu, notes] = [
      'https://contoso.sharepoint.com/sites/a/plan.docx',
      'https://contoso.sharepoint.com/sites/b/menu.docx',
      'https://contoso.sharepoint.com/sites/c/notes.docx',
    ];
    const answer = await answered({
      '/me/drive/sharedWithMe': list(remote('d1'), remote('d1', plan), remote('d1', notes), { ...(remote('d5') as object), webUrl: menu }),
      '/me/drive/recent': list({ webUrl: menu, parentReference: { driveId: 'd2' } }),
      '/me/insights/used': list({ resourceReference: { id: 'drives/b!d3/items/1', webUrl: notes } }),
      '/drives/d1': err(refusal(403)),
      '/drives/d2': err(refusal(403)),
      '/drives/b!d3': err(refusal(403)),
      '/drives/d5': err(refusal(403)),
    });

    expect((answer['missing'] as ReadonlyArray<Record<string, unknown>>).map(({ name, source, foundBy }) => [source, name, foundBy])).toEqual([
      ['/drives/d1', plan, ['sharedWithMe']],
      ['/drives/d5', menu, ['sharedWithMe']],
      ['/drives/d2', menu, ['activity']],
      ['/drives/b!d3', notes, ['activity']],
    ]);
  });

  it('a list of recent files and the other libraries of a known site are named too', async () => {
    const answer = await answered({
      '/me/drives': list(library('d1', 'Offsite')),
      '/me/insights/trending': err(refusal(403)),
      '/sites/contoso.sharepoint.com:/sites/Offsite:/drives': err(refusal(423)),
    });

    expect(answer['missing']).toEqual([
      { part: 'drive', reason: 'refused', name: '/me/insights/trending', source: '/me/insights/trending', foundBy: ['activity'], error: refusal(403) },
      {
        part: 'drive',
        reason: 'refused',
        name: 'https://contoso.sharepoint.com/sites/Offsite',
        source: '/sites/contoso.sharepoint.com:/sites/Offsite:/drives',
        foundBy: ['siteLibrary'],
        error: refusal(423),
      },
    ]);
  });

  it('a library that is refused two times is named one time, with both ways', async () => {
    const answer = await answered({
      '/me/joinedTeams': list(TEAM),
      '/me/drive/sharedWithMe': list(remote('d1', 'https://contoso.sharepoint.com/sites/a/plan.docx')),
      '/teams/t1/channels': list({ id: 'c1', displayName: 'Board', membershipType: 'private' }),
      '/teams/t1/channels/c1/filesFolder': ok({ parentReference: { driveId: 'd1' } }),
      '/drives/d1': [err(refusal(403)), err(refusal(403))],
    });

    expect((answer['missing'] as ReadonlyArray<Record<string, unknown>>).map(({ source, foundBy }) => [source, foundBy])).toEqual([['/drives/d1', ['sharedWithMe', 'channel']]]);
  });

  it('a library that another way gave after the refusal is not missing', async () => {
    const answer = await answered({
      '/me/drive/sharedWithMe': list(remote('d1')),
      '/me/drive/recent': list({ parentReference: { driveId: 'd1' } }),
      '/drives/d1': [err(refusal(403)), ok(library('d1', 'Offsite'))],
    });

    expect((answer['value'] as ReadonlyArray<{ readonly id: string }>).map(({ id }) => id)).toEqual(['d1']);
    expect(answer).not.toHaveProperty('missing');
  });

  it('a refused group stays named when its library came another way, for the refusal does not tell which one it is', async () => {
    const answer = await answered({
      '/me/joinedTeams': list(TEAM),
      '/me/drive/sharedWithMe': list(remote('d1')),
      '/groups/t1/drive': err(refusal(403)),
      '/drives/d1': ok(library('d1', 'Offsite')),
    });

    expect((answer['value'] as ReadonlyArray<{ readonly id: string }>).map(({ id }) => id)).toEqual(['d1']);
    expect((answer['missing'] as ReadonlyArray<Record<string, unknown>>).map(({ source, name }) => [source, name])).toEqual([['/groups/t1/drive', 'Offsite']]);
  });

  it('a 404 is no gap, and a busy Microsoft stays an error of its own list', async () => {
    const answer = await answered({
      '/me/drives': list(library('d9', 'Offsite')),
      '/me/joinedTeams': list(TEAM, { id: 't2', displayName: 'Finance' }),
      '/me/drive/sharedWithMe': list(remote('d1')),
      '/groups/t1/drive': err(refusal(404)),
      '/groups/t2/drive': err(refusal(429)),
      '/drives/d1': err(refusal(404)),
    });

    expect(answer).not.toHaveProperty('missing');
    expect(answer['partialErrors']).toEqual([{ source: '/groups/t2/drive', error: refusal(429) }]);
  });
});
