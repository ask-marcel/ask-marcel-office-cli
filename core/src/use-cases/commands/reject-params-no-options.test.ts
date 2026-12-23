import { describe, expect, it } from 'bun:test';
import { z } from 'zod';
import { ok } from '../../domain/result.ts';
import { fakeCommand } from '../../test-helpers/command-package-fake.ts';
import { fakeGraphClient } from '../../test-helpers/graph-client-fake.ts';
import type { Command } from './command-types.ts';
import { withUnknownParamRejection } from './reject-unknown-params.ts';

// A command with no option ignored a param in silence: `get-mailbox-settings`
// with `select` gave the full answer (MCP audit 2026-12-23, G5).

const commandOf = (schema: Command['schema']): Command => withUnknownParamRejection({ ...fakeCommand({ options: [] }), schema, execute: async () => ok('ran') });

describe('a param for a command that has no option', () => {
  it.each([
    ['one param', { select: 'timeZone' }, '--select is not a parameter of this command, so it would have been ignored rather than applied. This command has no parameters.'],
    [
      'two params',
      { select: 'timeZone', topCount: '5' },
      '--select, --top-count are not parameters of this command, so it would have been ignored rather than applied. This command has no parameters.',
    ],
  ])('is refused with unknown_parameter: %s', async (_label, params, message) => {
    expect(await commandOf(z.object({})).execute(fakeGraphClient(), params)).toEqual({ ok: false, error: { type: 'validation_error', code: 'unknown_parameter', message } });
  });

  it('does not stop the command when there is none', async () => {
    expect(await commandOf(z.object({})).execute(fakeGraphClient(), {})).toEqual(ok('ran'));
  });

  it('is left to the command when its schema is not an object, because the names are not known', async () => {
    expect(await commandOf(z.record(z.string(), z.string())).execute(fakeGraphClient(), { select: 'timeZone' })).toEqual(ok('ran'));
  });
});
