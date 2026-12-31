import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { ConsentError, TranscriptConsent } from '../ports/transcript-consent.ts';

/*
 * The word of the person that the company allows apps to read transcripts:
 * asked before anything about a recording, and given one time with
 * `--company-allows-apps yes`. A program cannot read the switch of the company.
 */

const HOW_TO =
  'By default, Microsoft 365 does not allow it, and a program cannot see the setting. Ask the IT of your company: "May an app that runs on my computer with my own sign-in read the transcripts of my Teams meetings? The setting is in the Teams admin center: Meetings > Meeting settings > Transcript API access." When the answer is yes, confirm it one time: `download-meeting-transcript --company-allows-apps yes`. An AI agent does not confirm this by itself: it asks the person first.';

const notConfirmed = (why: string): Result<never, GraphError> =>
  err({ type: 'validation_error', code: 'transcript_access_not_confirmed', message: `${why} So nothing was asked for. ${HOW_TO}` });

const fileFailure = ({ message }: ConsentError): Result<never, GraphError> => err({ type: 'validation_error', code: 'transcript_access_not_saved', message });

const signedInAccount = async (graph: ReadGraph): Promise<Result<string, GraphError>> => {
  const me = await graph.get('/me?$select=id');
  if (!me.ok) return me;
  const id = (me.value as { readonly id?: unknown } | null)?.id;
  if (typeof id === 'string' && id !== '') return ok(id);
  return err({ type: 'api_error', status: 502, code: 'account_unknown', message: 'Microsoft did not say which account is signed in, so nothing was done.' });
};

const checkConsent = async (graph: ReadGraph, consent: TranscriptConsent): Promise<Result<void, GraphError>> => {
  const given = await consent.accountId();
  if (!given.ok) return notConfirmed(`The confirmation that your company allows apps to read meeting transcripts cannot be read (${given.error.message}).`);
  if (given.value === undefined) return notConfirmed('You did not confirm yet that your company allows apps to read meeting transcripts.');
  const account = await signedInAccount(graph);
  if (!account.ok) return account;
  return account.value === given.value
    ? ok(undefined)
    : notConfirmed('The confirmation that your company allows apps to read meeting transcripts was given for another Microsoft account.');
};

const saveConsent = async (graph: ReadGraph, consent: TranscriptConsent, answer: 'yes' | 'no'): Promise<Result<unknown, GraphError>> => {
  if (answer === 'no') {
    const removed = await consent.takeBack();
    return removed.ok ? ok({ companyAllowsApps: false }) : fileFailure(removed.error);
  }
  const account = await signedInAccount(graph);
  if (!account.ok) return account;
  const saved = await consent.give(account.value);
  return saved.ok ? ok({ companyAllowsApps: true, file: consent.path() }) : fileFailure(saved.error);
};

// The transcript command takes the word of the user when the registry is built, as a converting command takes its converters.
type ConsentCommand = Omit<ReadCommand, 'execute'> & { readonly createExecuteWithConsent: (consent: TranscriptConsent) => ReadCommand['execute'] };

const withConsent = ({ createExecuteWithConsent, ...rest }: ConsentCommand, consent: TranscriptConsent): ReadCommand => ({ ...rest, execute: createExecuteWithConsent(consent) });

export { checkConsent, saveConsent, withConsent };
export type { ConsentCommand };
