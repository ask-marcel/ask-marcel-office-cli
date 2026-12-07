import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import { err, ok } from '../domain/result.ts';
import type { TeamsRegion } from '../domain/teams-region.ts';
import type { TokenSource } from '../use-cases/ports/token-source.ts';
import { createAttachmentUpload } from './attachment-upload.ts';
import type { FetchFn } from './graph-request.ts';
import { createGraphRequestCore } from './graph-request.ts';

/*
 * A file attached to a calendar draft (Graph event-post-attachments and
 * attachment-createuploadsession): the same Outlook upload as for a mail
 * draft, on the attachments of the event. Under 3 MB in one POST; from 3 MB in
 * an upload session whose URL takes unsigned ranges; up to 150 MB.
 */

const tokens: TokenSource = {
  graphToken: async () => ok(accessTokenUnsafe('basic-token')),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

const UPLOAD_URL = "https://outlook.office.com/api/v2.0/Users('u1')/Events('e1')/AttachmentSessions('s1')?authtoken=opaque";
const LOCATION = "https://outlook.office.com/api/v2.0/Users('u1')/Events('e1')/Attachments('AAMk-ev-att=')";
const EVENT = { kind: 'calendar-draft', eventId: 'e1' } as const;

type Sent = { readonly method: string; readonly url: string; readonly authorization: string | null; readonly range: string | null; readonly body: unknown };

const graph = (sent: Sent[], answer: (method: string, range: string | null) => Response): FetchFn => {
  const fetchFn: FetchFn = async (url, init) => {
    const headers = new Headers(init?.headers);
    const method = init?.method ?? 'GET';
    const body = typeof init?.body === 'string' ? JSON.parse(init.body) : undefined;
    sent.push({ method, url, authorization: headers.get('authorization'), range: headers.get('content-range'), body });
    return answer(method, headers.get('content-range'));
  };
  return fetchFn;
};

const uploadWith = (fetchFn: FetchFn): ReturnType<typeof createAttachmentUpload> => createAttachmentUpload(createGraphRequestCore(tokens, fetchFn), fetchFn);

const outlook = (method: string, range: string | null): Response => {
  if (method === 'POST') return Response.json({ uploadUrl: UPLOAD_URL }, { status: 201 });
  const [, end, total] = /-(\d+)\/(\d+)$/.exec(range ?? '') ?? [];
  return Number(end) + 1 === Number(total) ? new Response(null, { status: 201, headers: { location: LOCATION } }) : Response.json({});
};

describe('a file attached to a calendar draft', () => {
  it('goes in one POST to the attachments of the event when it is under 3 MB', async () => {
    const sent: Sent[] = [];
    const answer = await uploadWith(graph(sent, () => Response.json({ id: 'ev-att-1' }, { status: 201 })))(EVENT, {
      name: 'agenda.txt',
      bytes: new TextEncoder().encode('hello'),
      contentType: 'text/plain',
    });
    expect(answer).toEqual(ok({ id: 'ev-att-1', name: 'agenda.txt', size: 5 }));
    expect(sent).toEqual([
      {
        method: 'POST',
        url: 'https://graph.microsoft.com/v1.0/me/events/e1/attachments',
        authorization: 'Bearer basic-token',
        range: null,
        body: { '@odata.type': '#microsoft.graph.fileAttachment', name: 'agenda.txt', contentBytes: 'aGVsbG8=', contentType: 'text/plain' },
      },
    ]);
  });

  it('opens an upload session on the event from 3 MB, sends unsigned ranges, and answers the attachment the Location names', async () => {
    const sent: Sent[] = [];
    const answer = await uploadWith(graph(sent, outlook))(EVENT, { name: 'deck.pptx', bytes: new Uint8Array(3_500_000) });
    expect(answer).toEqual(ok({ id: 'AAMk-ev-att=', name: 'deck.pptx', size: 3_500_000 }));
    expect(sent.map((s) => [s.method, s.url, s.authorization, s.range])).toEqual([
      ['POST', 'https://graph.microsoft.com/v1.0/me/events/e1/attachments/createUploadSession', 'Bearer basic-token', null],
      ['PUT', UPLOAD_URL, null, 'bytes 0-3276799/3500000'],
      ['PUT', UPLOAD_URL, null, 'bytes 3276800-3499999/3500000'],
    ]);
    expect(sent[0]?.body).toEqual({ AttachmentItem: { attachmentType: 'file', name: 'deck.pptx', size: 3_500_000 } });
  });

  it('refuses a file above 150000000 bytes before any request, in the words of a calendar draft', async () => {
    const sent: Sent[] = [];
    const answer = await uploadWith(graph(sent, outlook))(EVENT, { name: 'film.mp4', bytes: new Uint8Array(150_000_001) });
    expect(answer).toEqual(
      err({
        type: 'validation_error',
        code: 'attachment_too_large',
        message: 'film.mp4 is 150000001 bytes, above the limit of 150000000 bytes for an attachment of a calendar draft.',
      })
    );
    expect(sent).toEqual([]);
  });

  it('refuses an event id that would turn the upload into a send, before any request', async () => {
    const sent: Sent[] = [];
    const answer = await uploadWith(graph(sent, outlook))({ kind: 'calendar-draft', eventId: '../../me/sendMail?' }, { name: 'a.txt', bytes: new Uint8Array(1) });
    expect(sent).toEqual([]);
    expect(answer.ok ? undefined : answer.error.code).toBe('send_refused');
  });
});
