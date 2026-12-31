import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { Recording } from './meeting-recording.ts';

/*
 * May this person download the transcript of this recording? Asked before the
 * address of the transcripts, because that address may answer although the
 * organizer or the company blocked the download. Microsoft names no field that
 * tells it, so both checks must say yes, and each doubt stops the command:
 *
 * 1. Rights: the person can open and edit the file. Organizers set "Can't
 *    download" on the file, and by default only they and the co-organizers can
 *    download. So a person who can only view is always stopped.
 * 2. Download: the first byte of the video comes in the normal way. A company
 *    can block it for each person, also for the organizer.
 */

type SharePointReader = NonNullable<ReadGraph['getSharePoint']>;

// The bits of SP.BasePermissions in the low half: EditListItems and OpenItems.
const NEEDED = [0x4, 0x20] as const;
const LARGEST = 0xffffffff;

const refused = (why: string): Result<never, GraphError> =>
  err({
    type: 'api_error',
    status: 403,
    code: 'transcript_download_not_allowed',
    message: `The download of this transcript is blocked, or it is not sure that you may download it. So nothing was downloaded. Ask the organizer of the meeting to send you the transcript, or to give you edit rights on the recording. (${why})`,
  });

// A lost connection, a sign-in that ended or a busy service says nothing about
// the rights. The command stops too, with the words that say what to do.
const isPassing = (error: GraphError): boolean => {
  if (error.type === 'api_error') return error.status === 429 || error.status === 503;
  return error.type !== 'validation_error';
};

const stopped = (error: GraphError, what: string): Result<never, GraphError> => {
  if (isPassing(error)) return err(error);
  return refused(error.type === 'api_error' ? `${what}: HTTP ${error.status}` : what);
};

// SharePoint writes the 64 bits as two decimal numbers, `High` and `Low`.
const lowBits = (answer: unknown): number | undefined => {
  const low = typeof answer === 'object' && answer !== null ? (answer as { readonly Low?: unknown }).Low : undefined;
  if (typeof low !== 'string' || !/^\d{1,10}$/.test(low)) return undefined;
  return Number(low) <= LARGEST ? Number(low) : undefined;
};

const checkRights = async (read: SharePointReader, { host, rightsPath }: Recording): Promise<Result<void, GraphError>> => {
  if (rightsPath === undefined) return refused('Microsoft did not name the place of the recording, so your rights on it are not known');
  const answer = await read(host, rightsPath, 'json');
  if (!answer.ok) return stopped(answer.error, 'SharePoint did not say your rights on the recording');
  const bits = lowBits(answer.value);
  if (bits === undefined) return refused('the answer of SharePoint about your rights on the recording cannot be read');
  return NEEDED.every((bit) => Math.floor(bits / bit) % 2 === 1) ? ok(undefined) : refused('you have no edit rights on the recording');
};

const checkDownload = async (graph: ReadGraph, { driveId, itemId }: Recording): Promise<Result<void, GraphError>> => {
  const content = await graph.getBinary(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/content`);
  if (!content.ok) return stopped(content.error, 'the normal download of the video was refused');
  const address = (content.value as { readonly '@microsoft.graph.downloadUrl'?: unknown } | null)?.['@microsoft.graph.downloadUrl'];
  if (typeof address !== 'string') return refused('Microsoft gave no download address for the video');
  const first = await graph.fetchUrl(address, { firstByteOnly: true });
  if (!first.ok) return stopped(first.error, 'the normal download of the video did not give its first byte');
  const came = (first.value as { readonly firstByte?: unknown } | null)?.firstByte === true;
  return came ? ok(undefined) : refused('the normal download of the video gave no clear answer');
};

const checkTranscriptPermission = async (graph: ReadGraph, read: SharePointReader, recording: Recording): Promise<Result<void, GraphError>> => {
  const rights = await checkRights(read, recording);
  return rights.ok ? checkDownload(graph, recording) : rights;
};

export { checkTranscriptPermission };
