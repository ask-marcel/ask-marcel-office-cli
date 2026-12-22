import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { parseSharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { buildShareToken } from '@ask-marcel/office-core/use-cases/commands/share-token.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { RecordingLink } from './recording-link.ts';

/*
 * The file of a meeting recording, found through Graph with the basic token.
 * SharePoint needs the drive, the item and the host. The host is the one Graph
 * gives in the `webUrl` of the file, never one made from the tenant name: a
 * channel recording is on the site host, another one on the OneDrive host, and
 * a tenant can have more hosts.
 */

type Recording = { readonly host: SharePointHost; readonly driveId: string; readonly itemId: string };

type DriveItem = {
  readonly id?: unknown;
  readonly webUrl?: unknown;
  readonly file?: { readonly mimeType?: unknown };
  readonly parentReference?: { readonly driveId?: unknown };
};

const pathOf = (link: RecordingLink): string =>
  link.kind === 'url'
    ? `/shares/${buildShareToken(link.url)}/driveItem`
    : `/drives/${encodeURIComponent(link.driveId)}/items/${encodeURIComponent(link.itemId)}?$select=id,webUrl,file,parentReference`;

const isVideo = (item: DriveItem): boolean => typeof item.file?.mimeType === 'string' && item.file.mimeType.startsWith('video/');

const notARecording = (): Result<never, GraphError> =>
  err({ type: 'validation_error', code: 'not_a_recording', message: 'The file is not a video, so it is not a meeting recording. Give the link of the recording (an .mp4 file).' });

const hostOf = (webUrl: unknown): Result<SharePointHost, unknown> =>
  typeof webUrl === 'string' && URL.canParse(webUrl) ? parseSharePointHost(new URL(webUrl).host) : err(undefined);

const recordingOf = (item: DriveItem): Result<Recording, GraphError> => {
  if (!isVideo(item)) return notARecording();
  const host = hostOf(item.webUrl);
  const driveId = item.parentReference?.driveId;
  if (!host.ok || typeof driveId !== 'string' || typeof item.id !== 'string') {
    return err({ type: 'api_error', status: 502, code: 'recording_not_located', message: 'Graph found the recording but did not give its drive, its id or its SharePoint host.' });
  }
  return ok({ host: host.value, driveId, itemId: item.id });
};

// Graph's answer for a file of a tenant where the user is only a guest
// (resolve-drive-share-link.ts). The SharePoint token is for the own tenant.
const inPartnerTenant = (error: GraphError): boolean => error.code === 'invalidAudienceUri';

const findRecording = async (graph: ReadGraph, link: RecordingLink): Promise<Result<Recording, GraphError>> => {
  const found = await graph.get(pathOf(link));
  if (found.ok) return recordingOf(found.value as DriveItem);
  if (!inPartnerTenant(found.error)) return found;
  return err({
    type: 'api_error',
    status: 401,
    code: 'recording_in_partner_tenant',
    message:
      'The recording is in another organization, where you are a guest. This command reads the recordings of your own organization only. Read the transcript in the Teams recap.',
  });
};

export { findRecording };
export type { Recording };
