import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import * as calendarLink from './resolve-calendar-link.ts';
import * as driveShareLink from './resolve-drive-share-link.ts';
import * as mailLink from './resolve-mail-link.ts';
import * as teamsLink from './resolve-teams-link.ts';

/*
 * The id that a link resolver gives is the id that Graph takes. Outlook on the
 * web writes the id of a mail or of an event in its address with `/` where
 * Graph has `-` and with `+` where Graph has `_`, then with percent codes.
 * Before, the resolvers gave the id with `/` and `+`, and `get-mail-message`
 * refused it ("Resource not found for the segment").
 *
 * Outlook on the web also opens on a fourth host, `outlook.cloud.microsoft`.
 */

const mail = async (url: string): Promise<unknown> => mailLink.execute(fakeReadGraph(), { url });
const event = async (url: string): Promise<unknown> => calendarLink.execute(fakeReadGraph(), { url });

// The same id, as Outlook writes it in an address and as Graph takes it.
const IN_ADDRESS = 'AAMkAGI2THVS%2FAAAAAAEMAAC0x%2BAAA%3D';
const FOR_GRAPH = 'AAMkAGI2THVS-AAAAAAEMAAC0x_AAA=';
const HOSTS = 'outlook.office.com, outlook.office365.com, outlook.live.com, outlook.cloud.microsoft';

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

describe('the host outlook.cloud.microsoft', () => {
  it('is a host of resolve-mail-link, for a path-style link and for an OWA query link', async () => {
    expect(await mail(`https://outlook.cloud.microsoft/mail/inbox/id/${IN_ADDRESS}`)).toEqual(ok({ messageId: FOR_GRAPH }));
    expect(await mail(`https://outlook.cloud.microsoft/owa/?ItemID=${IN_ADDRESS}`)).toEqual(ok({ messageId: FOR_GRAPH }));
  });

  it('is a host of resolve-calendar-link', async () => {
    expect(await event(`https://outlook.cloud.microsoft/calendar/item/${IN_ADDRESS}`)).toEqual(ok({ eventId: FOR_GRAPH }));
  });

  it('is in the list of hosts that each refusal and each `--url` option gives', async () => {
    expect(await mail('https://example.com/mail/inbox/id/AAMkAGI2THVS_message_id')).toEqual(
      err({
        type: 'validation_error',
        message: `--url: not an Outlook mail link. Expected shapes: \`https://outlook.office.com/owa/?itemid=AAMkA...\`, \`https://outlook.office.com/mail/inbox/id/AAMkA...\`, or \`https://outlook.office.com/mail/AAMkA...\`. Hosts accepted: ${HOSTS}.`,
      })
    );
    expect(await event('https://example.com/calendar/item/AAMkAGI2')).toEqual(
      err({
        type: 'validation_error',
        message: `--url: not an Outlook calendar item link. Expected shapes: \`https://outlook.office.com/calendar/item/AAMkA...\` (path-style), or \`https://outlook.office.com/owa/?itemid=AAMkA...&path=/calendar/item\` (OWA query). Hosts accepted: ${HOSTS}.`,
      })
    );
    const hostsAsCode = 'Accepted hosts: `outlook.office.com`, `outlook.office365.com`, `outlook.live.com`, `outlook.cloud.microsoft`. Accepted shapes: ';
    expect(mailLink.meta.options?.[0]?.description).toStartWith(`Outlook web URL for a single mail message. ${hostsAsCode}`);
    expect(calendarLink.meta.options?.[0]?.description).toStartWith(`Outlook web URL for a single calendar item. ${hostsAsCode}`);
  });

  it('is a mail link or a calendar link for the two other resolvers, which point at the right command', async () => {
    const onDrive = async (url: string): Promise<unknown> => driveShareLink.execute(fakeReadGraph(), { url });
    const onTeams = async (url: string): Promise<unknown> => teamsLink.execute(fakeReadGraph(), { url });
    expect(await onDrive(`https://outlook.cloud.microsoft/mail/inbox/id/${IN_ADDRESS}`)).toMatchObject({ error: { code: 'cli_reject_mail_link_on_drive_share_resolver' } });
    expect(await onDrive(`https://outlook.cloud.microsoft/calendar/item/${IN_ADDRESS}`)).toMatchObject({ error: { code: 'cli_reject_calendar_link_on_drive_share_resolver' } });
    expect(await onTeams(`https://outlook.cloud.microsoft/mail/inbox/id/${IN_ADDRESS}`)).toMatchObject({ error: { code: 'cli_reject_mail_link_on_teams_resolver' } });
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
