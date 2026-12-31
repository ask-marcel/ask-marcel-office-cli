import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ConsentError, TranscriptConsent } from '../use-cases/ports/transcript-consent.ts';

/** The word of the user in memory, for a test. `given()` says for which account it stands. */
export const fakeTranscriptConsent = (account?: string, overrides: Partial<TranscriptConsent> = {}): TranscriptConsent & { readonly given: () => string | undefined } => {
  const state: { account: string | undefined } = { account };
  const set = (next: string | undefined): Result<void, ConsentError> => {
    state.account = next;
    return ok(undefined);
  };
  return {
    path: () => '/home/alex/.ask-marcel/transcript-access.json',
    accountId: async () => ok(state.account),
    give: async (id) => set(id),
    takeBack: async () => set(undefined),
    ...overrides,
    given: () => state.account,
  };
};
