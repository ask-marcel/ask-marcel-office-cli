import { describe, expect, it } from 'bun:test';
import { graphWithNoSession, NO_SESSION, recipientRefusal } from '../../test-helpers/no-session-graph.ts';
import { runWrite } from '../../test-helpers/run-write.ts';

/*
 * The planned attendees of a calendar draft are mail addresses that go into
 * the body as text. The two commands refuse a text that has not the form of a
 * mail address, as the mail drafts do for a recipient, before the read of the
 * time zone of the mailbox: the refusal comes with no session too.
 */

const MEETING = { subject: 'Budget review', start: '2026-11-20T14:00', end: '2026-11-20T15:00' };

const DRAFTS = [
  { name: 'create-calendar-draft', base: MEETING },
  { name: 'update-calendar-draft', base: { eventId: 'ev-a' } },
];

// Each value that goes on to the first read: addresses with the two separators, an empty value, and no value.
const GOOD_PLANNED: Array<Record<string, string>> = [{ plannedAttendees: 'a@example.com;b@example.com, c@example.com;' }, { plannedAttendees: '' }, {}];

describe('the check of the planned attendees of a calendar draft', () => {
  it.each(DRAFTS)('$name refuses a planned attendee that is not a mail address before the read of the time zone, with no session', async ({ name, base }) => {
    const { graph, calls } = graphWithNoSession();

    const run = await runWrite(graph, name, { ...base, plannedAttendees: 'a@example.com; not-an-address, b@example.com' });

    expect(run['error']).toEqual(recipientRefusal('--planned-attendees', 2));
    expect(calls).toEqual([]);
  });

  it.each(DRAFTS)('$name refuses a name that is not an address in a dry-run too', async ({ name, base }) => {
    const { graph, calls } = graphWithNoSession();

    const run = await runWrite(graph, name, { ...base, plannedAttendees: 'Bob Smith' }, { dryRun: true });

    expect(run['error']).toEqual(recipientRefusal('--planned-attendees', 1));
    expect(calls).toEqual([]);
  });

  it.each(DRAFTS)('$name goes on to its first read when each planned attendee is an address, when the value is empty, and when it is not given', async ({ name, base }) => {
    for (const planned of GOOD_PLANNED) {
      const { graph, calls } = graphWithNoSession();

      const run = await runWrite(graph, name, { ...base, ...planned });

      expect(run['error']).toMatchObject({ source: 'cli', message: NO_SESSION.message });
      expect(calls).toEqual(['get']);
    }
  });
});
