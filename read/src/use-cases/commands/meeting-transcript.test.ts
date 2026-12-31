import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import type { ReadGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { fakeTranscriptConsent } from '../../test-helpers/transcript-consent-fake.ts';
import { createExecuteWithConsent } from './meeting-transcript.ts';

// The transcript of a recording, through the command's own entry. Hosts,
// people, ids and words are invented.

const FILE = 'https://contoso-my.sharepoint.com/personal/alex_contoso_com/Documents/Recordings/Weekly%20sync.mp4';
const SHARED = `/shares/u!${Buffer.from(FILE).toString('base64url')}/driveItem`;
const LIST = '/_api/v2.1/drives/b!AA%2FA/items/01AAAA/media/transcripts';
const IDS = { siteUrl: 'https://contoso-my.sharepoint.com/personal/alex_contoso_com', listId: '0a1b2c3d-0000-4000-8000-00000000000a', listItemId: '12' };
const VIDEO = { id: '01AAAA', webUrl: FILE, file: { mimeType: 'video/mp4' }, parentReference: { driveId: 'b!AA/A' }, sharepointIds: IDS };
const ITEM = '/drives/b!AA%2FA/items/01AAAA?$select=id,webUrl,file,parentReference,sharepointIds';
const ME = '/me?$select=id';
const SECRET = { temporaryDownloadUrl: 'https://contoso-my.sharepoint.com/x?tempauth=eyJleaked-secret', displayName: 'Weekly sync' };
const EN = { id: 't/en', languageTag: 'en-US', createdDateTime: '2030-01-01T00:00:00Z', ...SECRET };
const FR = { id: 't-fr', languageTag: 'fr-FR', createdDateTime: '2030-01-02T00:00:00Z', ...SECRET };
const ENTRIES = { entries: [{ speakerDisplayName: 'Zoé Martin', startOffset: '00:00:03', text: 'We ship the beta on Friday.' }] };
const VTT = 'WEBVTT\n\n00:00:03.000 --> 00:00:05.000\nWe ship on Friday, Zoé.\n';

type Answer = Result<unknown, GraphError>;
type Run = { readonly result: Answer; readonly graph: ReadonlyArray<string>; readonly sharePoint: ReadonlyArray<string> };

const execute = createExecuteWithConsent(fakeTranscriptConsent('account-1'));

// Every check says yes here (meeting-transcript-checks.test.ts has the checks). `sharePoint`
// holds the requests to the address of the transcripts. Graph answers the item; SharePoint answers the list, then the content in the form asked.
const run = async (params: Record<string, string>, answers: { item?: Answer; list?: Answer; content?: Answer } = {}): Promise<Run> => {
  const [asked, sent]: [string[], string[]] = [[], []];
  const graph: ReadGraph = fakeReadGraph({
    get: async (path) => {
      if (path === ME) return ok({ id: 'account-1' });
      asked.push(path);
      return answers.item ?? ok(VIDEO);
    },
    getBinary: async () => ok({ '@microsoft.graph.downloadUrl': 'https://contoso-my.sharepoint.com/download' }),
    fetchUrl: async () => ok({ firstByte: true }),
    getSharePoint: async (host, path, body) => {
      if (path.endsWith('/effectiveBasePermissions')) return ok({ High: '0', Low: '36' });
      sent.push(`${host} ${path} ${body}`);
      if (path === LIST) return answers.list ?? ok({ value: [EN] });
      return answers.content ?? ok(body === 'json' ? ENTRIES : VTT);
    },
  });
  const result = await execute(graph, params);
  // Whatever the outcome, nothing of the download address is in the answer.
  for (const secret of ['tempauth', 'eyJleaked', 'temporaryDownloadUrl']) expect(JSON.stringify(result)).not.toContain(secret);
  return { result, graph: asked, sharePoint: sent };
};

const failed = (status: number, code: string): Answer => err({ type: 'api_error', status, code, message: 'as sent' });

const errorOf = ({ result }: Run): GraphError => {
  if (result.ok) throw new Error('expected an error');
  return result.error;
};

describe('the transcript of a meeting recording', () => {
  it('is markdown by default: the link is resolved through Graph, and the list and the content come from the host of the file', async () => {
    const { result, graph, sharePoint } = await run({ url: FILE });
    const text = '**Zoé Martin** (00:00:03): We ship the beta on Friday.\n';
    expect(result).toEqual(ok({ contentType: 'text/markdown', size: text.length + 1, text }));
    expect(graph).toEqual([SHARED, ITEM]);
    expect(sharePoint).toEqual([`contoso-my.sharepoint.com ${LIST} json`, `contoso-my.sharepoint.com ${LIST}/t%2Fen/streamContent?format=json json`]);
  });

  it('is taken from the drive and the item when they are given, on the host that Graph names for the file', async () => {
    const item = ok({ ...VIDEO, webUrl: 'https://Contoso.sharepoint.com/sites/Project/x.mp4', sharepointIds: { ...IDS, siteUrl: 'https://contoso.sharepoint.com/sites/Project' } });
    const { graph, sharePoint } = await run({ driveId: 'b!AA/A', itemId: '01AAAA', format: 'markdown' }, { item });
    expect(graph).toEqual([ITEM]);
    expect(sharePoint[0]).toBe(`contoso.sharepoint.com ${LIST} json`);
  });

  it('is the content as SharePoint sent it for --format vtt and --format json, with its size in bytes', async () => {
    const json = '{ "entries":  [] }';
    for (const [format, contentType, text] of [
      ['vtt', 'text/vtt', VTT],
      ['json', 'application/json', json],
    ] as const) {
      const { result, sharePoint } = await run({ url: FILE, format }, { content: ok(text) });
      expect(result).toEqual(ok({ contentType, size: Buffer.byteLength(text), text }));
      expect(sharePoint[1]).toBe(`contoso-my.sharepoint.com ${LIST}/t%2Fen/streamContent?format=${format} text`);
    }
  });

  it('is in the language asked, and every format has the note that lists the others', async () => {
    for (const [format, language] of [
      ['markdown', 'fr'],
      ['vtt', 'fr-FR'],
    ] as const) {
      const { result, sharePoint } = await run({ url: FILE, format, language }, { list: ok({ value: [EN, FR] }) });
      expect(result).toMatchObject({ ok: true, value: { note: '2 transcripts: en-US, fr-FR (used, the language you asked for). Pass --language to choose.' } });
      expect(sharePoint[1]).toContain('/t-fr/streamContent');
    }
  });

  it('puts the note about the languages before the note about the times', async () => {
    const content = ok({ entries: [{ speakerDisplayName: 'Sam Rivera', startOffset: 'soon', text: 'Yes.' }] });
    const { result } = await run({ url: FILE }, { list: ok({ value: [EN, FR] }), content });
    expect(result).toMatchObject({ ok: true, value: { note: expect.stringMatching(/^2 transcripts: .*; some times could not be read/) } });
  });
});

describe('the options of the transcript command', () => {
  it('are refused before any request when they do not name one recording', async () => {
    const wrong: ReadonlyArray<Record<string, string>> = [
      {},
      { driveId: 'd' },
      { itemId: 'i' },
      { url: FILE, driveId: 'd' },
      { url: FILE, itemId: 'i' },
      { url: FILE, driveId: 'd', itemId: 'i' },
    ];
    for (const params of wrong) {
      const refused = await run(params);
      expect(refused.result).toEqual(err({ type: 'validation_error', message: 'give either --url, or --drive-id with --item-id' }));
      expect([...refused.graph, ...refused.sharePoint]).toEqual([]);
    }
  });

  it('are refused by name, and a value that is not a language tag is not repeated', async () => {
    for (const [params, named] of [
      [{ url: 'no link' }, '--url'],
      [{ url: 'https://example.com/x.mp4' }, '--url: not a link to a meeting recording'],
      [{ url: FILE, format: 'pdf' }, '--format'],
      [{ driveId: '', itemId: 'i' }, '--drive-id is empty'],
      [{ driveId: 'd', itemId: '' }, '--item-id is empty'],
      [{ driveId: '..', itemId: 'i' }, '--drive-id is not an id'],
      [{ driveId: 'd', itemId: '.' }, '--item-id is not an id'],
      [{ driveId: 'secret\uD800', itemId: 'i' }, '--drive-id is not an id'],
      [{ driveId: 'd', itemId: 'secret\uD800' }, '--item-id is not an id'],
      ...['../secret', 'x', 'en-!!', `en-${'secret'.repeat(9)}`, 'en-US ', ' en-US', '7en'].map(
        (language) => [{ url: FILE, language }, '--language is not a language tag'] as const
      ),
    ] as const) {
      const error = errorOf(await run(params));
      expect(error.type).toBe('validation_error');
      expect(error.message).toContain(named);
      expect(error.message).not.toContain('secret');
    }
  });
});

describe('a transcript that cannot be read', () => {
  it('is refused with no SharePoint call when the file is not found or is not a recording', async () => {
    for (const [item, code] of [
      [failed(404, 'itemNotFound'), 'itemNotFound'],
      [ok({ ...VIDEO, file: { mimeType: 'application/pdf' } }), 'not_a_recording'],
    ] as const) {
      const refused = await run({ url: FILE }, { item });
      expect(errorOf(refused).code).toBe(code);
      expect(refused.sharePoint).toEqual([]);
    }
  });

  it('is explained in the words of the user for a 403 and a 404, on the list and on the content, with the status kept', async () => {
    for (const [status, code, words] of [
      [403, 'transcript_access_denied', 'You cannot read the transcript of this recording'],
      [404, 'transcript_not_found', 'SharePoint found no transcript'],
    ] as const) {
      const runs = [
        await run({ url: FILE }, { list: failed(status, 'x') }),
        await run({ url: FILE }, { content: failed(status, 'x') }),
        await run({ url: FILE, format: 'vtt' }, { content: failed(status, 'x') }),
      ];
      for (const refused of runs) expect(errorOf(refused)).toMatchObject({ type: 'api_error', status, code, message: expect.stringContaining(words) });
    }
  });

  it('gives any other failure as it is, such as a wait asked by SharePoint or an auth package that must be updated', async () => {
    const throttled = err({ type: 'api_error', status: 429, message: 'wait', retryAfterSeconds: 7 } as const);
    const oldHelper = err({ type: 'auth_failed', code: 'invalid_arguments', message: 'update @ask-marcel/office-auth' } as const);
    for (const failure of [throttled, oldHelper]) expect((await run({ url: FILE }, { list: failure })).result).toEqual(failure);
  });

  it('is an error of its own for no transcript, an unknown language, and an answer that is not a transcript', async () => {
    expect(errorOf(await run({ url: FILE }, { list: ok({ value: [] }) }))).toMatchObject({ code: 'no_transcript', message: expect.stringContaining('has no transcript') });
    expect(errorOf(await run({ url: FILE, language: 'de' })).code).toBe('transcript_language_not_found');
    expect(errorOf(await run({ url: FILE }, { content: ok({}) })).code).toBe('transcript_unreadable');
  });

  it('is refused, in every format, when its text holds a download link with a secret, and the error does not repeat it', async () => {
    for (const mark of ['tempauth=', 'TempAuth=', 'tempauth%3D']) {
      const link = `https://contoso-my.sharepoint.com/x?${mark}eyJleaked`;
      for (const [format, content] of [
        ['vtt', link],
        ['json', link],
        ['markdown', { entries: [{ speakerDisplayName: 'Alex Martin', startOffset: '00:00:01', text: link }] }],
      ] as const) {
        const refused = await run({ url: FILE, format }, { content: ok(content) });
        expect(errorOf(refused)).toMatchObject({ type: 'api_error', status: 502, code: 'transcript_holds_a_secret' });
        expect(JSON.stringify(refused.result)).not.toContain('eyJleaked');
      }
    }
  });

  it('is refused as well when the secret is written with a JSON escape', async () => {
    const content = ok(String.raw`{"x":"https://contoso-my.sharepoint.com/x?tempauth\u003deyJleaked"}`);
    expect(errorOf(await run({ url: FILE, format: 'json' }, { content })).code).toBe('transcript_holds_a_secret');
  });

  it('is given when a person only says the word TempAuth', async () => {
    expect((await run({ url: FILE, format: 'vtt' }, { content: ok('WEBVTT\n\nWe spoke of TempAuth.') })).result).toMatchObject({ ok: true });
  });

  it('needs a graph with a SharePoint token source, and says so before any request', async () => {
    const result = await execute(fakeReadGraph({ get: async () => failed(500, 'must not be asked') }), { url: FILE });
    expect(result).toMatchObject({
      ok: false,
      error: { type: 'auth_failed', code: 'secondary_token_unavailable', message: expect.stringContaining('no SharePoint token source') },
    });
  });
});
