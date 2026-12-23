import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { execute } from './find-mail-drafts.ts';

/*
 * The schema of Graph lets each field of a draft but its id be null. One such draft must not hide the others: the
 * caller would make a second draft for a mail that has one.
 */

const KIM = { emailAddress: { address: 'kim@example.com' } };
const REPLY = { id: 'reply', subject: 'RE: Contoso', conversationId: 'conv-1', toRecipients: [KIM] };

const search = async (drafts: ReadonlyArray<unknown>, params: Record<string, string>): Promise<unknown> =>
  execute(fakeReadGraph({ get: async () => ok({ value: drafts }) }), params);

const answer = (matches: ReadonlyArray<unknown>, conversationIds: ReadonlyArray<string>, scanned: number, recipientUnknown: ReadonlyArray<unknown> = []): unknown =>
  ok({ matches, recipientUnknown, conversationIds, scanned, scanLimit: 50 });

describe('a draft with fields that are null', () => {
  it('does not hide the draft of the thread, whichever of its fields is null', async () => {
    const empty = { id: 'empty', subject: null, conversationId: null, toRecipients: null, ccRecipients: null, lastModifiedDateTime: null, webLink: null };

    expect(await search([empty, REPLY], { subject: 'Contoso' })).toEqual(answer([REPLY], ['conv-1'], 2));
  });

  it('is found by its subject, and gives no thread id when it has none', async () => {
    const loose = { id: 'loose', subject: 'Contoso', conversationId: null };

    const found = await search([loose, REPLY], { subject: 'Contoso' });

    expect(found).toStrictEqual(answer([loose, REPLY], ['conv-1'], 2));
  });

  it('is the draft of a thread with an empty subject when its subject is null', async () => {
    const nameless = { id: 'nameless', subject: null };

    expect(await search([nameless, REPLY], { subject: 'RE:' })).toEqual(answer([nameless], [], 2));
  });

  it('is found by a recipient beside one with no address', async () => {
    const half = { id: 'half', subject: 'Contoso', toRecipients: [{ emailAddress: null }, { emailAddress: { address: null } }], ccRecipients: [KIM] };

    expect(await search([half], { subject: 'Contoso', toRecipients: 'kim@example.com' })).toEqual(answer([half], [], 1));
    expect(await search([half], { subject: 'Contoso', toRecipients: 'null' })).toEqual(answer([], [], 1, [half]));
  });
});

describe('a draft with no id', () => {
  it('still makes the list unreadable: nobody can open or change it', async () => {
    expect(await search([{ ...REPLY, id: null }], { subject: 'Contoso' })).toMatchObject({ ok: false, error: { code: 'drafts_list_unreadable' } });
  });
});

describe('a draft with the right subject whose recipients nobody can read', () => {
  const TO_KIM = { subject: 'Contoso', toRecipients: 'kim@example.com' };
  const of = (fields: Record<string, unknown>): Record<string, unknown> => ({ id: 'odd', subject: 'RE: Contoso', conversationId: 'conv-9', ...fields });

  it('is named apart, never as a match: it can be the draft that the caller looks for', async () => {
    const noAddress = { emailAddress: { name: 'Kim', address: null } };
    const unknown = [
      of({}),
      of({ toRecipients: [], ccRecipients: null }),
      of({ toRecipients: [noAddress] }),
      of({ toRecipients: [{ emailAddress: { address: ' ' } }] }),
      of({ toRecipients: [{ emailAddress: { address: 'other@example.com' } }], ccRecipients: [noAddress] }),
    ];

    for (const draft of unknown) expect([draft, await search([draft, REPLY], TO_KIM)]).toEqual([draft, answer([REPLY], ['conv-1'], 2, [draft])]);
  });

  it('is not named when each recipient is known, when the subject is another one, or when it matches', async () => {
    const other = of({ toRecipients: [{ emailAddress: { address: 'other@example.com' } }] });
    const elsewhere = of({ subject: 'Fabrikam', toRecipients: [] });
    const both = of({ toRecipients: [KIM, { emailAddress: null }] });

    expect(await search([other, elsewhere, both], TO_KIM)).toEqual(answer([both], ['conv-9'], 3));
  });

  it('is no match for the empty place that a comma too many leaves in the search', async () => {
    const draft = of({ toRecipients: [{ emailAddress: { address: null } }] });

    expect(await search([draft], { subject: 'Contoso', toRecipients: 'kim@example.com, ,' })).toEqual(answer([], [], 1, [draft]));
  });

  it('is a match when the search names no recipient', async () => {
    const draft = of({ toRecipients: [] });

    expect(await search([draft], { subject: 'Contoso' })).toEqual(answer([draft], ['conv-9'], 1));
  });
});
