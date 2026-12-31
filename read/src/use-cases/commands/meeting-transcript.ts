import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';
import type { ReadGraph, SharePointApiPath } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { TranscriptConsent } from '../ports/transcript-consent.ts';
import { markdownEnvelope } from './channel-message-page.ts';
import type { Recording } from './meeting-recording.ts';
import { findRecording } from './meeting-recording.ts';
import type { Choice } from './meeting-transcript-choice.ts';
import { chooseTranscript, LANGUAGE_TAG, readTranscripts } from './meeting-transcript-choice.ts';
import { checkConsent, saveConsent } from './meeting-transcript-consent.ts';
import { transcriptMarkdown } from './meeting-transcript-markdown.ts';
import { checkTranscriptPermission } from './meeting-transcript-permission.ts';
import type { RecordingLink } from './recording-link.ts';
import { parseRecordingLink } from './recording-link.ts';

/*
 * The transcript of a Teams meeting, read from its recording file. Graph has no
 * route to it with the scopes of the CLI, so the last two calls go to the
 * SharePoint REST API of the host that holds the file, with a SharePoint token.
 *
 * The content comes from `streamContent` with the bearer. The list answer also
 * has a `temporaryDownloadUrl` with a secret in it: it is never read or shown.
 *
 * Three things must be a clear yes before the address of the transcripts is
 * asked: the word of the user about the company (meeting-transcript-consent.ts),
 * the rights on the recording and its normal download
 * (meeting-transcript-permission.ts). A refusal after that ends the command: it
 * tries no other address and no other format.
 */

// An id goes into the address of a request. Half of a character pair cannot be
// written there (encodeURIComponent throws on it), and `.` or `..` alone would
// make another address (path-id.ts), so they are refused here.
const idOf = z
  .string()
  .min(1)
  .regex(/^(?!\.{1,2}$)\P{Surrogate}*$/u, 'is not an id');

const schema = z.object({
  url: z.url().optional(),
  driveId: idOf.optional(),
  itemId: idOf.optional(),
  format: z.enum(['markdown', 'vtt', 'json']).optional(),
  companyAllowsApps: z.enum(['yes', 'no']).optional(),
  language: z.string().regex(LANGUAGE_TAG, 'is not a language tag (such as en-US or fr)').optional(),
});

type Params = z.infer<typeof schema>;
type SharePointReader = NonNullable<ReadGraph['getSharePoint']>;
type RawFormat = 'vtt' | 'json';

const CONTENT_TYPE: Readonly<Record<RawFormat, string>> = { vtt: 'text/vtt', json: 'application/json' };

const linkOf = ({ url, driveId, itemId }: Params): Result<RecordingLink, GraphError> => {
  if (url !== undefined && driveId === undefined && itemId === undefined) return parseRecordingLink(url);
  if (url === undefined && driveId !== undefined && itemId !== undefined) return ok({ kind: 'ids', driveId, itemId });
  return err({ type: 'validation_error', message: 'give either --url, or --drive-id with --item-id' });
};

const transcriptsPath = ({ driveId, itemId }: Recording): SharePointApiPath =>
  `/_api/v2.1/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/media/transcripts`;

// SharePoint's refusals in the words of the user; any other error stands.
const explained = (error: GraphError): GraphError => {
  if (error.type !== 'api_error') return error;
  if (error.status === 403) {
    return {
      ...error,
      code: 'transcript_access_denied',
      message: 'You cannot read the transcript of this recording: you have no access to it, or its owner blocked the download.',
    };
  }
  if (error.status === 404) {
    return {
      ...error,
      code: 'transcript_not_found',
      message:
        'SharePoint found no transcript at the address of this recording: the meeting was not transcribed, or the recording was moved or deleted. Look at the recap of the meeting in Teams.',
    };
  }
  return error;
};

// A link with `tempauth` in it opens a file with no sign-in. The content of a
// transcript should have none, but vtt and json are the text of SharePoint as it
// is, so a text that holds one is refused whole, and not cut.
const SECRET_LINK = /tempauth(?:=|%3d|\\u003d)/i;

const withNoSecret = (content: { readonly text: string }): Result<unknown, GraphError> =>
  SECRET_LINK.test(content.text)
    ? err({
        type: 'api_error',
        status: 502,
        code: 'transcript_holds_a_secret',
        message: 'The transcript holds a download link with a secret in it, so it is not given. Read the transcript in the Teams recap.',
      })
    : ok(content);

const rawContent = (text: string, format: RawFormat, note: string | undefined): { readonly text: string } & Record<string, unknown> => ({
  contentType: CONTENT_TYPE[format],
  size: new TextEncoder().encode(text).byteLength,
  text,
  ...(note === undefined ? {} : { note }),
});

const download = async (read: SharePointReader, recording: Recording, { id, note }: Choice, format: Params['format']): Promise<Result<unknown, GraphError>> => {
  const content = `${transcriptsPath(recording)}/${encodeURIComponent(id)}/streamContent` as const;
  if (format === 'vtt' || format === 'json') {
    const raw = await read(recording.host, `${content}?format=${format}`, 'text');
    return raw.ok ? withNoSecret(rawContent(String(raw.value), format, note)) : err(explained(raw.error));
  }
  const entries = await read(recording.host, `${content}?format=json`, 'json');
  if (!entries.ok) return err(explained(entries.error));
  const markdown = transcriptMarkdown(entries.value);
  return markdown.ok ? withNoSecret(markdownEnvelope(markdown.value.text, [...(note === undefined ? [] : [note]), ...markdown.value.notes])) : markdown;
};

const transcriptOf = async (read: SharePointReader, recording: Recording, { format, language }: Params): Promise<Result<unknown, GraphError>> => {
  const listed = await read(recording.host, transcriptsPath(recording), 'json');
  if (!listed.ok) return err(explained(listed.error));
  const transcripts = readTranscripts(listed.value);
  if (!transcripts.ok) return transcripts;
  const choice = chooseTranscript(transcripts.value, language);
  return choice.ok ? download(read, recording, choice.value, format) : choice;
};

const isAlone = (params: Params): boolean => Object.values(params).filter((value) => value !== undefined).length === 1;

const readTranscript = async (graph: ReadGraph, consent: TranscriptConsent, params: Params): Promise<Result<unknown, GraphError>> => {
  const link = linkOf(params);
  if (!link.ok) return link;
  if (graph.getSharePoint === undefined) {
    return err({ type: 'auth_failed', code: 'secondary_token_unavailable', message: 'This graph has no SharePoint token source, so it cannot read a transcript.' });
  }
  const confirmed = await checkConsent(graph, consent);
  if (!confirmed.ok) return confirmed;
  const recording = await findRecording(graph, link.value);
  if (!recording.ok) return recording;
  const allowed = await checkTranscriptPermission(graph, graph.getSharePoint, recording.value);
  return allowed.ok ? transcriptOf(graph.getSharePoint, recording.value, params) : allowed;
};

const createExecuteWithConsent =
  (consent: TranscriptConsent): ReadCommand['execute'] =>
  async (graph, params) => {
    const parsed = schema.safeParse(params);
    if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
    const { companyAllowsApps } = parsed.data;
    if (companyAllowsApps === undefined) return readTranscript(graph, consent, parsed.data);
    if (isAlone(parsed.data)) return saveConsent(graph, consent, companyAllowsApps);
    return err({ type: 'validation_error', message: 'give --company-allows-apps alone: it saves your answer and reads no transcript' });
  };

export { createExecuteWithConsent, schema };
