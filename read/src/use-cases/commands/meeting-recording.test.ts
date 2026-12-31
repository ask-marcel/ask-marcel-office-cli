import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import type { Recording } from './meeting-recording.ts';
import { findRecording } from './meeting-recording.ts';

// The file of a recording, found through Graph. The host it gives receives a
// SharePoint token, so each answer that names no good host is refused.

const FILE = 'https://contoso-my.sharepoint.com/personal/alex_contoso_com/Documents/Recordings/Weekly%20sync.mp4';
const LIST_ID = '0a1b2c3d-0000-4000-8000-00000000000a';
const IDS = { siteUrl: 'https://contoso-my.sharepoint.com/personal/alex_contoso_com', listId: LIST_ID, listItemId: '12' };
const RIGHTS = `/personal/alex_contoso_com/_api/web/lists(guid'${LIST_ID}')/items(12)/effectiveBasePermissions`;
const VIDEO = { id: '01AAAA', webUrl: FILE, file: { mimeType: 'video/mp4' }, parentReference: { driveId: 'b!AA/A' }, sharepointIds: IDS };
const ITEM = '/drives/b!AA%2FA/items/01AAAA?$select=id,webUrl,file,parentReference,sharepointIds';

const found = (answer: Result<unknown, GraphError>, asked: string[] = []): Promise<Result<Recording, GraphError>> =>
  findRecording(
    fakeReadGraph({
      get: async (path) => {
        asked.push(path);
        return answer;
      },
    }),
    { kind: 'url', url: FILE }
  );

const failed = (status: number, code: string): Result<never, GraphError> => err({ type: 'api_error', status, code, message: 'as sent' });

describe('the file of a recording', () => {
  it('is found by its link through the share address of Graph, with its drive, its id, its own host and the place where its rights are', async () => {
    const asked: string[] = [];
    expect(await found(ok(VIDEO), asked)).toEqual(ok({ host: sharePointHostUnsafe('contoso-my.sharepoint.com'), driveId: 'b!AA/A', itemId: '01AAAA', rightsPath: RIGHTS }));
    expect(asked).toEqual([`/shares/u!${Buffer.from(FILE).toString('base64url')}/driveItem`, ITEM]);
  });

  it('is found by its drive and its id, and the host is the one of its address, in lower case', async () => {
    const asked: string[] = [];
    const graph = fakeReadGraph({
      get: async (path) => {
        asked.push(path);
        return ok({ ...VIDEO, webUrl: 'https://Contoso.sharepoint.com/sites/Project/x.mp4' });
      },
    });
    expect(await findRecording(graph, { kind: 'ids', driveId: 'b!AA/A', itemId: '01/A' })).toMatchObject({ ok: true, value: { host: 'contoso.sharepoint.com' } });
    expect(asked).toEqual(['/drives/b!AA%2FA/items/01%2FA?$select=id,webUrl,file,parentReference,sharepointIds']);
  });

  it('is refused when it is not a video, a folder included', async () => {
    for (const file of [{ mimeType: 'application/pdf' }, { mimeType: 'x-video/mp4' }, { mimeType: 'videotex' }, {}, undefined]) {
      expect(await found(ok({ ...VIDEO, file }))).toMatchObject({
        ok: false,
        error: { type: 'validation_error', code: 'not_a_recording', message: expect.stringContaining('not a video') },
      });
    }
  });

  it('is refused when Graph names no drive, no id or a host that is not a SharePoint host', async () => {
    for (const change of [
      { id: 7 },
      { id: '..' },
      { id: '' },
      { parentReference: { driveId: '..' } },
      { parentReference: {} },
      { parentReference: undefined },
      { webUrl: undefined },
      { webUrl: 'x' },
      { webUrl: 'https://evil.example/x.mp4' },
    ]) {
      expect(await found(ok({ ...VIDEO, ...change }))).toMatchObject({
        ok: false,
        error: { type: 'api_error', status: 502, code: 'recording_not_located', message: expect.stringContaining('its drive, its id or its SharePoint host') },
      });
    }
  });

  it('has no place for its rights when Graph names none, a strange one, or one on another host', async () => {
    for (const change of [
      undefined,
      { ...IDS, siteUrl: undefined },
      { ...IDS, siteUrl: 'https://fabrikam.sharepoint.com/sites/x' },
      { ...IDS, siteUrl: 'https://evil.example/sites/x' },
      { ...IDS, siteUrl: 'https://contoso-my.sharepoint.com/' },
      { ...IDS, siteUrl: "https://contoso-my.sharepoint.com/sites/x')" },
      { ...IDS, siteUrl: 'https://contoso-my.sharepoint.com/x/sites/y' },
      { ...IDS, listId: `${LIST_ID}'` },
      { ...IDS, listId: `x${LIST_ID}` },
      { ...IDS, listId: 7 },
      { ...IDS, listItemId: '12)' },
      { ...IDS, listItemId: 'x12' },
      { ...IDS, listItemId: '' },
      { ...IDS, listItemId: 12 },
    ]) {
      const recording = await found(ok({ ...VIDEO, sharepointIds: change }));
      expect(recording.ok).toBe(true);
      expect(recording.ok && 'rightsPath' in recording.value).toBe(false);
    }
  });

  it('has the place for its rights on each kind of site, a last slash or not', async () => {
    for (const site of ['sites/Project', 'teams/Project', 'sites/Project/sub-site', 'sites/Project/']) {
      const recording = await found(ok({ ...VIDEO, sharepointIds: { ...IDS, siteUrl: `https://Contoso-my.sharepoint.com/${site}` } }));
      expect(recording).toMatchObject({ ok: true, value: { rightsPath: `/${site.replace(/\/$/, '')}/_api/web/lists(guid'${LIST_ID}')/items(12)/effectiveBasePermissions` } });
    }
  });

  it('is refused when the link leads to a file, and the file itself is then not found', async () => {
    const gone = failed(404, 'itemNotFound');
    const graph = fakeReadGraph({ get: async (path) => (path.startsWith('/shares/') ? ok(VIDEO) : gone) });
    expect(await findRecording(graph, { kind: 'url', url: FILE })).toEqual(gone);
  });

  it('is not supported in a partner organization, and any other Graph error is given as it is', async () => {
    const partner = await found(failed(401, 'invalidAudienceUri'));
    if (partner.ok) throw new Error('expected an error');
    expect(partner.error).toMatchObject({ type: 'api_error', status: 401, code: 'recording_in_partner_tenant' });
    expect(partner.error.message).toContain('another organization');
    expect(await found(failed(404, 'itemNotFound'))).toEqual(failed(404, 'itemNotFound'));
  });
});
