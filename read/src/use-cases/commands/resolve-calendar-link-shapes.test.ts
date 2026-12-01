import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import * as calendarLink from './resolve-calendar-link.ts';
import * as teamsLink from './resolve-teams-link.ts';

// The link shapes that resolve-calendar-link takes and the shapes that it
// refuses, with the full refusal: its type, its words and its code. The last
// group is the shape check that the four resolvers share (link-shape.ts), seen
// through resolve-teams-link.

const event = async (url: string): Promise<unknown> => calendarLink.execute(fakeReadGraph(), { url });
const onTeams = async (url: string): Promise<unknown> => teamsLink.execute(fakeReadGraph(), { url });

const NOT_CALENDAR = err({
  type: 'validation_error',
  message:
    '--url: not an Outlook calendar item link. Expected shapes: `https://outlook.office.com/calendar/item/AAMkA...` (path-style), or `https://outlook.office.com/owa/?itemid=AAMkA...&path=/calendar/item` (OWA query). Hosts accepted: outlook.office.com, outlook.office365.com, outlook.live.com, outlook.cloud.microsoft.',
});
const MAIL_LINK = err({
  type: 'validation_error',
  message: '--url looks like an Outlook mail message link, not a calendar item link.',
  code: 'cli_reject_mail_link_on_calendar_resolver',
});
const NOT_TEAMS = err({
  type: 'validation_error',
  message: '--url: not a Teams message link. Expected shape: https://teams.microsoft.com/l/message/<chat-id>/<message-id>[?tenantId=...&groupId=...]',
});
const teamsRefusal = (code: string): unknown => expect.objectContaining({ error: expect.objectContaining({ code }) });

const ID = 'AAMkAGI2THVS_event_id';
const OUTLOOK = 'https://outlook.office.com';

describe('resolve-calendar-link: the link shapes that it takes', () => {
  it('takes the `ItemID` and the camel-case `itemId` query of an OWA calendar link', async () => {
    expect(await event(`${OUTLOOK}/owa/?ItemID=${ID}&path=/calendar/item`)).toEqual(ok({ eventId: ID }));
    expect(await event(`${OUTLOOK}/owa/?itemId=${ID}&path=/calendar/item`)).toEqual(ok({ eventId: ID }));
  });
});

describe('resolve-calendar-link: the link shapes that it refuses', () => {
  it('refuses a calendar path that is not `/calendar/item/<id>`', async () => {
    expect(await event(`${OUTLOOK}/calendar/view/${ID}`)).toEqual(NOT_CALENDAR);
    expect(await event(`${OUTLOOK}/people/item/${ID}`)).toEqual(NOT_CALENDAR);
  });

  it('refuses an OWA calendar link with an empty `itemid` or with no `itemid`', async () => {
    expect(await event(`${OUTLOOK}/owa/?itemid=&path=/calendar/item`)).toEqual(NOT_CALENDAR);
    expect(await event(`${OUTLOOK}/owa/?path=/calendar/item`)).toEqual(NOT_CALENDAR);
  });

  it('refuses a calendar `path` query on a path that is not `/owa`', async () => {
    expect(await event(`${OUTLOOK}/people/?itemid=${ID}&path=/calendar/item`)).toEqual(NOT_CALENDAR);
  });

  it('refuses a path that is not mail and not OWA with the generic refusal, not with the mail code', async () => {
    expect(await event(`${OUTLOOK}/people/?view=1`)).toEqual(NOT_CALENDAR);
  });

  it('refuses an OWA link whose `path` starts with `/mail` with the mail code, and one whose `path` only ends with `/mail` with the generic refusal', async () => {
    expect(await event(`${OUTLOOK}/owa/?itemid=${ID}&path=/mail/inbox`)).toEqual(MAIL_LINK);
    expect(await event(`${OUTLOOK}/owa/?itemid=${ID}&path=/people/mail`)).toEqual(NOT_CALENDAR);
  });
});

describe('the shape check that the resolvers share', () => {
  it('reads an OWA link as a calendar link only when its `path` query starts with `/calendar`', async () => {
    expect(await onTeams(`${OUTLOOK}/owa/?itemid=${ID}&path=/calendar/item`)).toEqual(teamsRefusal('cli_reject_calendar_link_on_teams_resolver'));
    expect(await onTeams(`${OUTLOOK}/owa/?itemid=${ID}&path=/mail/inbox`)).toEqual(teamsRefusal('cli_reject_mail_link_on_teams_resolver'));
    expect(await onTeams(`${OUTLOOK}/owa/?itemid=${ID}&path=/people/calendar`)).toEqual(teamsRefusal('cli_reject_mail_link_on_teams_resolver'));
  });

  it('does not read a host that only looks like SharePoint or like the OneDrive short link as a sharing link', async () => {
    expect(await onTeams('https://contoso.sharepoint.com.evil.example/x')).toEqual(NOT_TEAMS);
    expect(await onTeams('https://1drv.ms.evil.example/x')).toEqual(NOT_TEAMS);
    expect(await onTeams('https://evil1drv.ms/x')).toEqual(NOT_TEAMS);
  });
});
