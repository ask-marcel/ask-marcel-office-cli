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
const VIDEO = { id: '01AAAA', webUrl: FILE, file: { mimeType: 'video/mp4' }, parentReference: { driveId: 'b!AA/A' } };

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
  it('is found by its link through the share address of Graph, with its drive, its id and its own host', async () => {
    const asked: string[] = [];
    expect(await found(ok(VIDEO), asked)).toEqual(ok({ host: sharePointHostUnsafe('contoso-my.sharepoint.com'), driveId: 'b!AA/A', itemId: '01AAAA' }));
    expect(asked).toEqual([`/shares/u!${Buffer.from(FILE).toString('base64url')}/driveItem`]);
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
    expect(asked).toEqual(['/drives/b!AA%2FA/items/01%2FA?$select=id,webUrl,file,parentReference']);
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
    for (const change of [{ id: 7 }, { parentReference: {} }, { parentReference: undefined }, { webUrl: undefined }, { webUrl: 'x' }, { webUrl: 'https://evil.example/x.mp4' }]) {
      expect(await found(ok({ ...VIDEO, ...change }))).toMatchObject({
        ok: false,
        error: { type: 'api_error', status: 502, code: 'recording_not_located', message: expect.stringContaining('its drive, its id or its SharePoint host') },
      });
    }
  });

  it('is not supported in a partner organization, and any other Graph error is given as it is', async () => {
    const partner = await found(failed(401, 'invalidAudienceUri'));
    if (partner.ok) throw new Error('expected an error');
    expect(partner.error).toMatchObject({ type: 'api_error', status: 401, code: 'recording_in_partner_tenant' });
    expect(partner.error.message).toContain('another organization');
    expect(await found(failed(404, 'itemNotFound'))).toEqual(failed(404, 'itemNotFound'));
  });
});
