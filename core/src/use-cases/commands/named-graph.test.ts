import { describe, expect, it } from 'bun:test';
import type { GraphError } from '../../domain/graph-error.ts';
import { err, ok } from '../../domain/result.ts';
import type { NameSource } from './bin-names.ts';
import { withNamedErrors } from './named-graph.ts';

const NAMES: NameSource = {
  binName: 'office-here',
  bins: { auth: 'office-auth', read: 'office-read', write: 'office-write' },
};
const RAW = 'Run `{auth-bin} status`, or `{bin} help-json`.';
const FILLED = 'Run `office-auth status`, or `office-here help-json`.';

describe('a graph whose errors name the programs', () => {
  it('fills the message and the hint of an error, and keeps its other fields', async () => {
    const refused: GraphError = {
      type: 'api_error',
      status: 403,
      code: '{bin}',
      message: RAW,
      hint: RAW,
      retryAfterSeconds: 7,
    };
    const graph = withNamedErrors({ get: async () => err(refused) }, NAMES);

    expect(await graph.get()).toStrictEqual(err({ ...refused, message: FILLED, hint: FILLED }));
  });

  it('gives an answer as it is: a mail can hold the same text', async () => {
    const graph = withNamedErrors({ get: async () => ok({ message: RAW, error: { message: RAW } }) }, NAMES);

    expect(await graph.get()).toStrictEqual(ok({ message: RAW, error: { message: RAW } }));
  });

  it('gives each call what the caller gave, and keeps a member that is no call', async () => {
    const graph = withNamedErrors(
      {
        label: 'mine',
        get: async (path: string, headers?: Record<string, string>) => ok({ path, headers }),
      },
      NAMES
    );

    expect(graph.label).toBe('mine');
    expect(await graph.get('/me', { prefer: 'x' })).toStrictEqual(ok({ path: '/me', headers: { prefer: 'x' } }));
  });

  it('leaves an answer of another form, and a graph that is no record, as they are', async () => {
    const odd = withNamedErrors(
      {
        none: async () => undefined,
        nothing: async () => null,
        text: async () => ({ ok: false, error: RAW }),
      },
      NAMES
    );

    expect(await odd.none()).toBeUndefined();
    expect(await odd.nothing()).toBeNull();
    expect(await odd.text()).toStrictEqual({ ok: false, error: RAW });
    expect(withNamedErrors(null, NAMES)).toBeNull();
    expect(withNamedErrors(7, NAMES)).toBe(7);
  });
});
