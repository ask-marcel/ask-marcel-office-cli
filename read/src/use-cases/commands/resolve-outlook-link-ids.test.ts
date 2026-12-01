import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import * as calendarLink from './resolve-calendar-link.ts';
import * as mailLink from './resolve-mail-link.ts';

/*
 * The id that a link resolver gives is the id that Graph takes. Outlook on the
 * web writes the id of a mail or of an event in its address with `/` where
 * Graph has `-` and with `+` where Graph has `_`, then with percent codes.
 * Before, the resolvers gave the id with `/` and `+`, and `get-mail-message`
 * refused it ("Resource not found for the segment").
 */

const mail = async (url: string): Promise<unknown> => mailLink.execute(fakeReadGraph(), { url });
const event = async (url: string): Promise<unknown> => calendarLink.execute(fakeReadGraph(), { url });

// The same id, as Outlook writes it in an address and as Graph takes it.
const IN_ADDRESS = 'AAMkAGI2THVS%2FAAAAAAEMAAC0x%2BAAA%3D';
const FOR_GRAPH = 'AAMkAGI2THVS-AAAAAAEMAAC0x_AAA=';

describe('resolve-mail-link: the id that Graph takes', () => {
  it('gives the id of a path-style link with `-` for `/` and `_` for `+`', async () => {
    expect(await mail(`https://outlook.office.com/mail/inbox/id/${IN_ADDRESS}`)).toEqual(ok({ messageId: FOR_GRAPH }));
  });

  it('gives the id of an OWA query link in the same form', async () => {
    expect(await mail(`https://outlook.office365.com/owa/?ItemID=${IN_ADDRESS}&exvsurl=1&viewmodel=ReadMessageItem`)).toEqual(ok({ messageId: FOR_GRAPH }));
  });

  it('gives the id of a legacy short link in the same form', async () => {
    expect(await mail(`https://outlook.office.com/mail/${IN_ADDRESS}`)).toEqual(ok({ messageId: FOR_GRAPH }));
  });

  it('reads a `+` that an OWA query has with no percent code as a `+` of the id, not as a space', async () => {
    expect(await mail('https://outlook.office.com/owa/?itemid=AAMkAGI2+THVS+AAA=')).toEqual(ok({ messageId: 'AAMkAGI2_THVS_AAA=' }));
  });

  it('changes each `/` and each `+` of an id, not only the first', async () => {
    expect(await mail('https://outlook.office.com/mail/inbox/id/AAMk%2FA%2FB%2BC%2BD')).toEqual(ok({ messageId: 'AAMk-A-B_C_D' }));
  });

  it('does not change an id that is in the Graph form', async () => {
    expect(await mail(`https://outlook.office.com/mail/inbox/id/${FOR_GRAPH}`)).toEqual(ok({ messageId: FOR_GRAPH }));
  });
});

describe('resolve-calendar-link: the id that Graph takes', () => {
  it('gives the id of a path-style link with `-` for `/` and `_` for `+`', async () => {
    expect(await event(`https://outlook.office.com/calendar/item/${IN_ADDRESS}`)).toEqual(ok({ eventId: FOR_GRAPH }));
  });

  it('gives the id of an OWA query link in the same form', async () => {
    expect(await event(`https://outlook.office.com/owa/?itemid=${IN_ADDRESS}&exvsurl=1&path=/calendar/item`)).toEqual(ok({ eventId: FOR_GRAPH }));
  });
});

describe('the answer text of the two Outlook resolvers', () => {
  it('says that the id is in the form that Graph takes', () => {
    const form = 'is in the form that Graph takes (the `/` and the `+` of the Outlook address are `-` and `_`)';
    expect(mailLink.meta.responseShape).toBe(
      `\`{ messageId: string }\`. \`messageId\` ${form}, ready to pass to \`get-mail-message --message-id <id>\` or \`convert-mail-to-markdown --message-id <id>\`.`
    );
    expect(calendarLink.meta.responseShape).toBe(`\`{ eventId: string }\`. \`eventId\` ${form}, ready to pass to \`get-calendar-event --event-id <id>\`.`);
  });
});
