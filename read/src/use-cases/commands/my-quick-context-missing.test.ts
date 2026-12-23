import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { commands } from '../../composition/read-commands.ts';

const BUSY: GraphError = {
  type: 'api_error',
  status: 429,
  message: 'TooManyRequests',
  retryAfterSeconds: 30,
};

const contextWhen = async (refused: (path: string) => boolean): Promise<Record<string, unknown>> => {
  const graph = fakeReadGraph({
    get: async (path) => (refused(path) ? err(BUSY) : ok({ id: 'x', value: [] })),
  });
  const result = await commands['my-quick-context']?.execute(graph, {});
  if (result?.ok !== true) throw new Error('the command failed');
  return result.value as Record<string, unknown>;
};
const refusedValue = (name: string): Record<string, unknown> => ({
  part: 'value',
  reason: 'refused',
  name,
  error: BUSY,
});

describe('naming the values of the quick context that Graph refused', () => {
  it('each refused read is given with the field it leaves empty and its error', async () => {
    const fields: ReadonlyArray<readonly [string, ReadonlyArray<string>]> = [
      ['/me/drive', ['primaryDriveId']],
      ['/me/mailFolders/inbox', ['inboxId']],
      ['/me/calendar', ['primaryCalendarId']],
      ['/me/planner/plans', ['primaryPlannerPlanId']],
      ['/me/onenote/notebooks', ['defaultNotebookId']],
      ['/me/joinedTeams', ['firstJoinedTeamId']],
      ['/me/drive/recent', ['recentDriveItemId']],
      ['/me/mailboxSettings', ['tenantTimeZone', 'tenantLocale', 'tenantWorkingHours']],
    ];
    for (const [route, names] of fields) {
      expect((await contextWhen((path) => path.split('?')[0] === route))['missing']).toEqual(names.map((name) => refusedValue(name)));
    }
    expect((await contextWhen((path) => path !== '/me'))['missing']).toEqual(fields.flatMap(([, names]) => names.map((name) => refusedValue(name))));
  });

  it('nothing is missing when every read came, although a user can have no plan and no team', async () => {
    expect(await contextWhen(() => false)).not.toHaveProperty('missing');
  });
});
