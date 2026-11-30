import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import { graphWithNoSession, recipientRefusal } from '../../test-helpers/no-session-graph.ts';
import { runWrite } from '../../test-helpers/run-write.ts';

/*
 * Graph does not check the address of a recipient of a draft: `--to-recipients
 * not-an-address` made a draft with that recipient (live proof 2026-11-26).
 * create-mail-draft refuses a text that has not the form of a mail address
 * (one "@", no space, a dot in the part after the "@") before its first Graph
 * call, so the refusal comes with no session too.
 */

const NEW_DRAFT = { subject: 'Agenda', bodyContent: 'The figures.', toRecipients: 'alice@example.com' };

// The recipients that create-mail-draft writes for `--to-recipients`, or the refusal.
const draftedTo = async (toRecipients: string): Promise<unknown> => {
  let written: unknown = 'no write';
  const graph = fakeWriteGraph({
    post: async (_path, body) => {
      written = (body as { readonly toRecipients: unknown }).toRecipients;
      return ok({ id: 'msg-1' });
    },
  });
  const run = await runWrite(graph, 'create-mail-draft', { ...NEW_DRAFT, toRecipients });
  return run['error'] ?? written;
};

describe('the form of a recipient address that create-mail-draft accepts', () => {
  it('refuses create-mail-draft --to-recipients not-an-address with invalid_recipient and no token error, with no session', async () => {
    const { graph, calls } = graphWithNoSession();

    const run = await runWrite(graph, 'create-mail-draft', { ...NEW_DRAFT, toRecipients: 'not-an-address' });

    expect(run['error']).toEqual(recipientRefusal('--to-recipients', 1));
    expect(calls).toEqual([]);
  });

  it('names the first bad list when two lists have a bad address: to, then cc, then bcc', async () => {
    const { graph } = graphWithNoSession();
    const lists = { ...NEW_DRAFT, ccRecipients: 'bob@example.com, bad-cc', bccRecipients: 'bad-bcc' };

    expect((await runWrite(graph, 'create-mail-draft', lists))['error']).toEqual(recipientRefusal('--cc-recipients', 2));
    expect((await runWrite(graph, 'create-mail-draft', { ...lists, ccRecipients: 'bob@example.com' }))['error']).toEqual(recipientRefusal('--bcc-recipients', 1));
    expect((await runWrite(graph, 'create-mail-draft', { ...lists, toRecipients: 'bad-to' }))['error']).toEqual(recipientRefusal('--to-recipients', 1));
  });

  it('does not put an address of the list in the refusal: the position is sufficient', async () => {
    const refusal = JSON.stringify(await draftedTo('bob@example.com, private.person'));

    expect(refusal).toContain('invalid_recipient');
    expect(refusal).not.toContain('bob@');
    expect(refusal).not.toContain('private.person');
  });

  it('counts the position without the empty items, which the list drops', async () => {
    expect(await draftedTo(', bob@example.com, , not-an-address,')).toEqual(recipientRefusal('--to-recipients', 2));
  });

  it.each([
    { why: 'has no "@"', address: 'not-an-address' },
    { why: 'has no "@" and a dot', address: 'example.com' },
    { why: 'has two "@"', address: 'bob@example@example.com' },
    { why: 'has two "@" together', address: 'bob@@example.com' },
    { why: 'has a space before the "@"', address: 'bob smith@example.com' },
    { why: 'has a space after the "@"', address: 'bob@exam ple.com' },
    { why: 'has a space after the dot', address: 'bob@example.c om' },
    { why: 'has a tab', address: 'bob\t@example.com' },
    { why: 'has a display name', address: 'Bob Smith <bob@example.com>' },
    { why: 'has no dot after the "@"', address: 'bob@localhost' },
    { why: 'has its only dot before the "@"', address: 'bob.smith@example' },
    { why: 'has nothing before the "@"', address: '@example.com' },
    { why: 'has nothing after the "@"', address: 'bob@' },
    { why: 'has nothing between the "@" and the dot', address: 'bob@.com' },
    { why: 'has nothing after the dot', address: 'bob@example.' },
    { why: 'has two dots together after the "@"', address: 'bob@example..com' },
    { why: 'has an "@" after the dot', address: 'bob@example.c@m' },
  ])('refuses an address that $why', async ({ address }) => {
    expect(await draftedTo(address)).toEqual(recipientRefusal('--to-recipients', 1));
  });

  it.each([
    { what: 'a short address', address: 'a@b.c' },
    { what: 'dots, a plus sign and a hyphen', address: 'first.last+tag@mail-1.example.co.uk' },
    { what: 'an apostrophe and an underscore', address: "o'neil_j@example.com" },
    { what: 'letters that are not ASCII', address: 'zoë@exämple.com' },
  ])('accepts $what and writes it as it is', async ({ address }) => {
    expect(await draftedTo(address)).toEqual([{ emailAddress: { address } }]);
  });

  it('keeps the forms of a list that worked before: spaces around an address, and empty items', async () => {
    const both = [{ emailAddress: { address: 'alice@example.com' } }, { emailAddress: { address: 'bob@example.com' } }];

    expect(await draftedTo('  alice@example.com ,, bob@example.com ,')).toEqual(both);
  });
});
