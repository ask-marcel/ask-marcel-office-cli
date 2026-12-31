import type { Result } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The one-time word of the user that the company allows apps to read meeting
 * transcripts. Microsoft has a switch for it that no program can read with the
 * sign-in of a user, so the person says it. It counts for one account only:
 * another sign-in can be of another company.
 */

/** `unreadable`: the store holds something else, or the read failed. `io_failed`: the write failed. */
export type ConsentError = { readonly type: 'unreadable' | 'io_failed'; readonly message: string };

export type TranscriptConsent = {
  /** Where the word is kept, as a message names it. */
  readonly path: () => string;
  /** The id of the account it was given for; undefined when it was not given. */
  readonly accountId: () => Promise<Result<string | undefined, ConsentError>>;
  readonly give: (accountId: string) => Promise<Result<void, ConsentError>>;
  readonly takeBack: () => Promise<Result<void, ConsentError>>;
};
