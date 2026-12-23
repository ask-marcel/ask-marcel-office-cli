import { describe, expect, it } from 'bun:test';
import { matchExistingDrafts } from './draft-dedup.ts';

const to = [{ emailAddress: { address: 'kim@example.com' } }];

describe('a draft with missing fields', () => {
  it('with no subject is a draft of the thread with an empty subject, and of no other thread', () => {
    const drafts = [
      { id: 'none', toRecipients: to },
      { id: 'empty', subject: '', toRecipients: to },
      { id: 'named', subject: 'Offer', toRecipients: to },
    ];

    expect(matchExistingDrafts(drafts, { subject: 'RE: ' }).map((draft) => draft.id)).toEqual(['none', 'empty']);
    expect(matchExistingDrafts(drafts, { subject: 'Offer' }).map((draft) => draft.id)).toEqual(['named']);
  });

  it('with no recipient, or with a recipient with no address, does not match a person', () => {
    const drafts = [
      { id: 'nobody', subject: 'Offer' },
      { id: 'no-address', subject: 'Offer', toRecipients: [{}, { emailAddress: {} }] },
      { id: 'kim', subject: 'Offer', toRecipients: [{}, ...to] },
    ];

    expect(matchExistingDrafts(drafts, { subject: 'Offer', recipients: ['kim@example.com'] }).map((draft) => draft.id)).toEqual(['kim']);
  });
});
