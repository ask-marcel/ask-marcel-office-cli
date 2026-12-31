import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { isPathId } from './path-id.ts';

/*
 * The transcripts that SharePoint lists for a recording, and the one to take.
 *
 * A recording can have the transcript of the meeting and translations of it.
 * With no language asked, the command takes the one in the spoken language.
 * Assumption: we know no field that marks it, so it is the earliest one, or
 * the first of the list when the dates are not there (probe P6 of the design).
 *
 * Only the fields below are read. The answer also holds `temporaryDownloadUrl`,
 * which has a secret in it, so no error and no note quotes an entry.
 */

type Transcript = { readonly id: string; readonly language: string; readonly created?: number };
type Choice = { readonly id: string; readonly note?: string };

const UNKNOWN_LANGUAGE = 'unknown language';

// A tag such as `en-US`, `fr` or `zh-Hans-CN`. The notes and the errors print the
// tags that SharePoint gives, so a text of another form is not taken as one.
const LANGUAGE_TAG = /^[a-z]{2,3}(?:-[a-z0-9]{2,8}){0,3}$/i;

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null;

// An id that would lead to another address: then the whole list is not trusted.
const hasStrangeId = (raw: unknown): boolean => isRecord(raw) && typeof raw['id'] === 'string' && !isPathId(raw['id']);

const transcriptOf = (raw: unknown): ReadonlyArray<Transcript> => {
  if (!isRecord(raw) || typeof raw['id'] !== 'string') return [];
  const created = Date.parse(String(raw['createdDateTime']));
  const language = typeof raw['languageTag'] === 'string' && LANGUAGE_TAG.test(raw['languageTag']) ? raw['languageTag'] : UNKNOWN_LANGUAGE;
  return [{ id: raw['id'], language, ...(Number.isNaN(created) ? {} : { created }) }];
};

const noTranscript = (): Result<never, GraphError> =>
  err({
    type: 'api_error',
    status: 404,
    code: 'no_transcript',
    message: 'This recording has no transcript: the meeting was not transcribed, or the transcript was deleted. Look at the recap of the meeting in Teams.',
  });

const readTranscripts = (answer: unknown): Result<ReadonlyArray<Transcript>, GraphError> => {
  const entries = isRecord(answer) ? answer['value'] : undefined;
  if (!Array.isArray(entries) || entries.some(hasStrangeId)) {
    return err({ type: 'api_error', status: 502, code: 'transcript_unreadable', message: 'SharePoint did not answer with a list of transcripts.' });
  }
  const transcripts = entries.flatMap(transcriptOf);
  return transcripts.length === 0 ? noTranscript() : ok(transcripts);
};

const languagesOf = (transcripts: ReadonlyArray<Transcript>): string => [...new Set(transcripts.map((transcript) => transcript.language))].join(', ');

// The transcripts in the language asked: the exact tag, else the tags that
// start with it (`fr` takes `fr-FR`).
const inLanguage = (transcripts: ReadonlyArray<Transcript>, asked: string): ReadonlyArray<Transcript> => {
  const wanted = asked.toLowerCase();
  const exact = transcripts.filter((transcript) => transcript.language.toLowerCase() === wanted);
  return exact.length > 0 ? exact : transcripts.filter((transcript) => transcript.language.toLowerCase().startsWith(`${wanted}-`));
};

const earliest = (transcripts: ReadonlyArray<Transcript>): { readonly taken: Transcript | undefined; readonly by: string } => {
  if (transcripts.some((transcript) => transcript.created === undefined)) return { taken: transcripts[0], by: 'the first of the list' };
  return { taken: transcripts.toSorted((a, b) => Number(a.created) - Number(b.created))[0], by: 'the earliest' };
};

const noteOf = (transcripts: ReadonlyArray<Transcript>, taken: Transcript, by: string): string => {
  const list = transcripts.map((transcript) => (transcript === taken ? `${transcript.language} (used, ${by})` : transcript.language)).join(', ');
  return `${transcripts.length} transcripts: ${list}. Pass --language to choose.`;
};

const languageError = (message: string): Result<never, GraphError> => err({ type: 'validation_error', code: 'transcript_language_not_found', message });

const chooseTranscript = (transcripts: ReadonlyArray<Transcript>, asked: string | undefined): Result<Choice, GraphError> => {
  const candidates = asked === undefined ? transcripts : inLanguage(transcripts, asked);
  if (asked !== undefined && new Set(candidates.map((candidate) => candidate.language.toLowerCase())).size > 1) {
    return languageError(`--language: more than one transcript is in that language: ${languagesOf(candidates)}. Give the full tag.`);
  }
  const { taken, by } = earliest(candidates);
  if (taken === undefined) return languageError(`--language: no transcript in that language. This recording has: ${languagesOf(transcripts)}.`);
  if (transcripts.length === 1) return ok({ id: taken.id });
  return ok({ id: taken.id, note: noteOf(transcripts, taken, candidates.length === 1 ? 'the language you asked for' : by) });
};

export { chooseTranscript, LANGUAGE_TAG, readTranscripts };
export type { Choice, Transcript };
