// Client-side draft de-duplication. A conversationId $filter on the Drafts
// folder is not a reliable "is there already a draft on this thread" check
// (reply/forward drafts split across conversationIds, and $filter on Drafts is
// not read-your-writes consistent), so matching happens here on the normalized
// subject plus, optionally, a shared recipient. Pure and IO-free by design.

// Reply/forward subject prefixes across the major Outlook locales, longest
// first so `FWD` wins over `FW` and `RV` over `R`. Each must be followed by an
// optional count marker (AW[2]:) and a colon, so a real word that merely starts
// with a prefix letter ("Report:") is never mistaken for one. Built from a
// string constant (like quote-boundary's label patterns) to keep the
// alternation readable and out of the regex-literal complexity budget.
const REPLY_FORWARD_TOKENS = 'FWD|ODP|FW|AW|WG|TR|RV|SV|VS|RE|R|V';
const REPLY_FORWARD_PREFIX = new RegExp(`^(?:(?:${REPLY_FORWARD_TOKENS})(?:\\[\\d+\\]|\\(\\d+\\))?\\s*[:：]\\s*)+`, 'i');

const normalizeThreadSubject = (subject: string): string => {
  const withoutPrefix = subject.trim().replace(REPLY_FORWARD_PREFIX, '');
  return withoutPrefix.replace(/\s+/g, ' ').trim().toLowerCase();
};

type DraftRecipient = { readonly emailAddress?: { readonly address?: string | null } | null };

type DraftForMatch = {
  readonly subject?: string | null;
  readonly toRecipients?: ReadonlyArray<DraftRecipient> | null;
  readonly ccRecipients?: ReadonlyArray<DraftRecipient> | null;
};

type DraftMatchCriteria = {
  readonly subject: string;
  readonly recipients?: ReadonlyArray<string>;
};

const draftRecipients = (draft: DraftForMatch): ReadonlyArray<DraftRecipient> => [...(draft.toRecipients ?? []), ...(draft.ccRecipients ?? [])];

// The address of a recipient in small letters, empty when Graph gives none.
const addressOf = (recipient: DraftRecipient): string => (recipient.emailAddress?.address ?? '').trim().toLowerCase();

const shareRecipient = (draft: DraftForMatch, wanted: ReadonlyArray<string>): boolean => {
  const present = new Set(draftRecipients(draft).map(addressOf));
  return wanted.some((address) => present.has(address.toLowerCase()));
};

const sameSubject = <T extends DraftForMatch>(drafts: ReadonlyArray<T>, subject: string): ReadonlyArray<T> => {
  const wanted = normalizeThreadSubject(subject);
  return drafts.filter((draft) => normalizeThreadSubject(draft.subject ?? '') === wanted);
};

const isMatch = (draft: DraftForMatch, wanted: ReadonlyArray<string>): boolean => wanted.length === 0 || shareRecipient(draft, wanted);

const matchExistingDrafts = <T extends DraftForMatch>(drafts: ReadonlyArray<T>, criteria: DraftMatchCriteria): ReadonlyArray<T> =>
  sameSubject(drafts, criteria.subject).filter((draft) => isMatch(draft, criteria.recipients ?? []));

// The drafts with the subject of the thread that are no match, and that have no recipient, or one with no address: nobody
// can say that they are for another person, so the caller must look at them before it makes a second draft.
const draftsWithUnknownRecipient = <T extends DraftForMatch>(drafts: ReadonlyArray<T>, criteria: DraftMatchCriteria): ReadonlyArray<T> =>
  sameSubject(drafts, criteria.subject).filter((draft) => {
    const addresses = draftRecipients(draft).map(addressOf);
    return !isMatch(draft, criteria.recipients ?? []) && (addresses.length === 0 || addresses.includes(''));
  });

export { draftsWithUnknownRecipient, matchExistingDrafts, normalizeThreadSubject };
export type { DraftForMatch, DraftMatchCriteria };
