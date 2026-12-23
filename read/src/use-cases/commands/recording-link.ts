import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { parseSharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';

/*
 * The links that a person can copy for a Teams meeting recording, and the file
 * each one names:
 *
 *   - the .mp4 file link of a chat and a sharing link (`:v:`): kept as it is;
 *   - the page that plays it, of Stream or of OneDrive
 *     (`.../_layouts/15/stream.aspx?id=<path of the file>`): the address of the
 *     file, because Graph resolves a file and not a page;
 *   - the Teams recap (`/l/meetingrecap`): the file that its query names.
 *
 * A link goes to no other host, and no error repeats it: it can hold a name.
 * The caller checks the URL with Zod first, so `new URL` does not throw.
 */

type RecordingLink = { readonly kind: 'url'; readonly url: string } | { readonly kind: 'ids'; readonly driveId: string; readonly itemId: string };

const FILE_PAGE = /\/_layouts\/15\/(?:stream|onedrive)\.aspx$/i;
const TEAMS_HOSTS: ReadonlySet<string> = new Set(['teams.microsoft.com', 'teams.cloud.microsoft']);
const RECAP_PATH = /^\/l\/meetingrecap\/?$/i;

// Assumption: Microsoft does not document the query of a recap link. These are
// the names we expect; a live link settles them (probe P5 of the design).
const RECAP_QUERY = { file: 'fileUrl', drive: 'driveId', item: 'driveItemId' } as const;

const refused = (code: string, message: string): Result<never, GraphError> => err({ type: 'validation_error', code, message });

const notARecordingLink = (): Result<never, GraphError> =>
  refused(
    'not_a_recording_link',
    '--url: not a link to a meeting recording. Give the link of the recording in OneDrive or SharePoint (`https://<name>.sharepoint.com/...`), its Stream page, or the Teams recap of the meeting.'
  );

const namesNoFile = (): Result<never, GraphError> =>
  refused('recording_link_without_file', '--url: this link names no recording file. In Teams or Stream, open the recording, use "Share" and "Copy link", and give that link.');

const isSharePoint = (url: URL): boolean => url.protocol === 'https:' && parseSharePointHost(url.host).ok;

// `id` is the path of the file on the host of the page, with no host in it.
const fileOfPage = (page: URL): Result<RecordingLink, GraphError> => {
  const path = page.searchParams.get('id') ?? '';
  if (!path.startsWith('/')) return namesNoFile();
  return ok({ kind: 'url', url: `https://${page.host}${path.split('/').map(encodeURIComponent).join('/')}` });
};

const sharePointLink = (url: URL, raw: string): Result<RecordingLink, GraphError> => (FILE_PAGE.test(url.pathname) ? fileOfPage(url) : ok({ kind: 'url', url: raw }));

const recapLink = (recap: URL): Result<RecordingLink, GraphError> => {
  const file = recap.searchParams.get(RECAP_QUERY.file);
  if (file !== null) return URL.canParse(file) && isSharePoint(new URL(file)) ? sharePointLink(new URL(file), file) : namesNoFile();
  const driveId = recap.searchParams.get(RECAP_QUERY.drive) ?? '';
  const itemId = recap.searchParams.get(RECAP_QUERY.item) ?? '';
  return driveId !== '' && itemId !== '' ? ok({ kind: 'ids', driveId, itemId }) : namesNoFile();
};

const parseRecordingLink = (raw: string): Result<RecordingLink, GraphError> => {
  const url = new URL(raw);
  if (isSharePoint(url)) return sharePointLink(url, raw);
  if (TEAMS_HOSTS.has(url.host) && RECAP_PATH.test(url.pathname)) return recapLink(url);
  return notARecordingLink();
};

export { parseRecordingLink };
export type { RecordingLink };
