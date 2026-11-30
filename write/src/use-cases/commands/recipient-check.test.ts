import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import { graphWithNoSession, recipientRefusal } from '../../test-helpers/no-session-graph.ts';
import { runWrite } from '../../test-helpers/run-write.ts';
import { commands } from './write-commands.ts';

/*
 * Each mail draft command checks the form of each address of each recipient
 * list before its first Graph call: in a run, in a dry-run, and for a library
 * caller. recipient-forms.test.ts has the forms that the check accepts.
 */

const NEW_DRAFT = { subject: 'Agenda', bodyContent: 'The figures.', toRecipients: 'alice@example.com' };
const FORWARD = { forwardMessageId: 'AAMk1', comment: 'For your action.', toRecipients: 'alice@example.com' };
const UPDATE = { messageId: 'AAMk1' };

const RECIPIENT_LISTS = [
  { name: 'create-mail-draft', option: '--to-recipients', key: 'toRecipients', base: NEW_DRAFT },
  { name: 'create-mail-draft', option: '--cc-recipients', key: 'ccRecipients', base: NEW_DRAFT },
  { name: 'create-mail-draft', option: '--bcc-recipients', key: 'bccRecipients', base: NEW_DRAFT },
  { name: 'update-mail-draft', option: '--to-recipients', key: 'toRecipients', base: UPDATE },
  { name: 'update-mail-draft', option: '--cc-recipients', key: 'ccRecipients', base: UPDATE },
  { name: 'update-mail-draft', option: '--bcc-recipients', key: 'bccRecipients', base: UPDATE },
  { name: 'create-forward-draft', option: '--to-recipients', key: 'toRecipients', base: FORWARD },
  { name: 'create-forward-draft', option: '--cc-recipients', key: 'ccRecipients', base: FORWARD },
];

describe('the check of each recipient list of the mail draft commands', () => {
  it.each(RECIPIENT_LISTS)('$name names $option and the position of the bad address, and makes no Graph call', async ({ name, option, key, base }) => {
    const { graph, calls } = graphWithNoSession();

    const run = await runWrite(graph, name, { ...base, [key]: 'bob@example.com, not-an-address, carol@example.com' });

    expect(run['error']).toEqual(recipientRefusal(option, 2));
    expect(calls).toEqual([]);
  });

  it.each(RECIPIENT_LISTS)('$name refuses a bad address of $option in a dry-run too', async ({ name, option, key, base }) => {
    const { graph, calls } = graphWithNoSession();

    const run = await runWrite(graph, name, { ...base, [key]: 'not-an-address' }, { dryRun: true });

    expect(run['error']).toEqual(recipientRefusal(option, 1));
    expect(calls).toEqual([]);
  });

  it.each(RECIPIENT_LISTS)('$name refuses a bad address of $option for a library caller, which has no run journal', async ({ name, option, key, base }) => {
    const { graph, calls } = graphWithNoSession();

    const result = await commands[name]?.execute(graph, { ...base, [key]: 'not-an-address' });

    expect(result).toEqual(err({ type: 'validation_error', code: 'invalid_recipient', message: recipientRefusal(option, 1).message }));
    expect(calls).toEqual([]);
  });

  it('still clears a list of update-mail-draft with an empty text', async () => {
    const patches: unknown[] = [];
    const graph = fakeWriteGraph({
      patch: async (_path, body) => {
        patches.push(body);
        return ok({ id: 'AAMk1' });
      },
    });

    const result = await commands['update-mail-draft']?.execute(graph, { ...UPDATE, toRecipients: '', ccRecipients: ' , ', bccRecipients: 'dave@example.com' });

    expect(result?.ok).toBe(true);
    expect(patches).toEqual([{ toRecipients: [], ccRecipients: [], bccRecipients: [{ emailAddress: { address: 'dave@example.com' } }] }]);
  });
});
