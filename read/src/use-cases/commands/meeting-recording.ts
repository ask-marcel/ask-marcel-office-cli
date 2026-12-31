import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { parseSharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { buildShareToken } from '@ask-marcel/office-core/use-cases/commands/share-token.ts';
import type { ReadGraph, SharePointApiPath } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { isPathId } from './path-id.ts';
import type { RecordingLink } from './recording-link.ts';

/*
 * The file of a meeting recording, found through Graph with the basic token.
 * SharePoint needs the drive, the item and the host. The host is the one Graph
 * gives in the `webUrl` of the file, never one made from the tenant name: a
 * channel recording is on the site host, another one on the OneDrive host, and
 * a tenant can have more hosts.
 *
 * `rightsPath` asks SharePoint which rights the user has on this file
 * (meeting-transcript-permission.ts). It is not there when Graph does not name
 * the place of the file in its list, and then the rights are not known.
 */

type Recording = { readonly host: SharePointHost; readonly driveId: string; readonly itemId: string; readonly rightsPath?: SharePointApiPath };

type DriveItem = {
  readonly id?: unknown;
  readonly webUrl?: unknown;
  readonly file?: { readonly mimeType?: unknown };
  readonly parentReference?: { readonly driveId?: unknown };
  readonly sharepointIds?: { readonly siteUrl?: unknown; readonly listId?: unknown; readonly listItemId?: unknown };
};

type FileIds = { readonly driveId: string; readonly itemId: string };

const itemPath = ({ driveId, itemId }: FileIds): string =>
  `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}?$select=id,webUrl,file,parentReference,sharepointIds`;

const isVideo = (item: DriveItem): boolean => typeof item.file?.mimeType === 'string' && item.file.mimeType.startsWith('video/');

const notARecording = (): Result<never, GraphError> =>
  err({ type: 'validation_error', code: 'not_a_recording', message: 'The file is not a video, so it is not a meeting recording. Give the link of the recording (an .mp4 file).' });

const hostOf = (webUrl: unknown): Result<SharePointHost, unknown> =>
  typeof webUrl === 'string' && URL.canParse(webUrl) ? parseSharePointHost(new URL(webUrl).host) : err(undefined);

const notLocated = (): Result<never, GraphError> =>
  err({ type: 'api_error', status: 502, code: 'recording_not_located', message: 'Graph found the recording but did not give its drive, its id or its SharePoint host.' });

const idsOf = (item: DriveItem): FileIds | undefined => {
  const driveId = item.parentReference?.driveId;
  return isPathId(driveId) && isPathId(item.id) ? { driveId, itemId: item.id } : undefined;
};

// The parts go into the address of a request, so each one has a strict form.
const SITE_PATH = /^\/(?:personal|sites|teams)\/[\w.~%/-]+$/;
const LIST_ID = /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i;
const LIST_ITEM_ID = /^\d{1,10}$/;

const textOf = (value: unknown): string => (typeof value === 'string' ? value : '');

// Only a site on the host of the file: that host gets the token.
const rightsPathOf = ({ sharepointIds }: DriveItem, host: SharePointHost): SharePointApiPath | undefined => {
  const site = textOf(sharepointIds?.siteUrl);
  const siteHost = hostOf(site);
  if (!siteHost.ok || siteHost.value !== host) return undefined;
  const path = new URL(site).pathname.replace(/\/$/, '');
  const list = textOf(sharepointIds?.listId);
  const listItem = textOf(sharepointIds?.listItemId);
  if (!SITE_PATH.test(path) || !LIST_ID.test(list) || !LIST_ITEM_ID.test(listItem)) return undefined;
  return `${path as `/sites/${string}`}/_api/web/lists(guid'${list}')/items(${listItem})/effectiveBasePermissions`;
};

const recordingOf = (item: DriveItem): Result<Recording, GraphError> => {
  if (!isVideo(item)) return notARecording();
  const host = hostOf(item.webUrl);
  const ids = idsOf(item);
  if (!host.ok || ids === undefined) return notLocated();
  const rightsPath = rightsPathOf(item, host.value);
  return ok({ host: host.value, ...ids, ...(rightsPath === undefined ? {} : { rightsPath }) });
};

// Graph's answer for a file of a tenant where the user is only a guest
// (resolve-drive-share-link.ts). The SharePoint token is for the own tenant.
const inPartnerTenant = (error: GraphError): boolean => error.code === 'invalidAudienceUri';

const explained = (error: GraphError): GraphError => {
  if (!inPartnerTenant(error)) return error;
  return {
    type: 'api_error',
    status: 401,
    code: 'recording_in_partner_tenant',
    message:
      'The recording is in another organization, where you are a guest. This command reads the recordings of your own organization only. Read the transcript in the Teams recap.',
  };
};

// A link gives the drive and the id first; the file itself says the rest.
const idsBehind = async (graph: ReadGraph, link: RecordingLink): Promise<Result<FileIds, GraphError>> => {
  if (link.kind === 'ids') return ok(link);
  const shared = await graph.get(`/shares/${buildShareToken(link.url)}/driveItem`);
  if (!shared.ok) return shared;
  const ids = idsOf(shared.value as DriveItem);
  return ids === undefined ? notLocated() : ok(ids);
};

const findRecording = async (graph: ReadGraph, link: RecordingLink): Promise<Result<Recording, GraphError>> => {
  const ids = await idsBehind(graph, link);
  if (!ids.ok) return err(explained(ids.error));
  const found = await graph.get(itemPath(ids.value));
  return found.ok ? recordingOf(found.value as DriveItem) : err(explained(found.error));
};

export { findRecording };
export type { Recording };
