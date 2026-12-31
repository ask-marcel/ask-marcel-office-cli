import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { fakeTranscriptConsent } from '../../test-helpers/transcript-consent-fake.ts';
import type { ConsentError, TranscriptConsent } from '../ports/transcript-consent.ts';
import { createExecuteWithConsent } from './meeting-transcript.ts';

// What must be a clear yes before the address of the transcripts is asked. The
// rule of each test: a no, a failure or an unclear answer sends nothing there.

const FILE = 'https://contoso-my.sharepoint.com/personal/alex_contoso_com/Documents/Recordings/x.mp4';
const IDS = { siteUrl: 'https://contoso-my.sharepoint.com/personal/alex_contoso_com', listId: '0a1b2c3d-0000-4000-8000-00000000000a', listItemId: '12' };
const VIDEO = { id: '01AAAA', webUrl: FILE, file: { mimeType: 'video/mp4' }, parentReference: { driveId: 'b!AA/A' }, sharepointIds: IDS };
const DOWNLOAD = 'https://contoso-my.sharepoint.com/_layouts/15/download.aspx?tempauth=eyJinvented';
const BLOCKED =
  'The download of this transcript is blocked, or it is not sure that you may download it. So nothing was downloaded. Ask the organizer of the meeting to send you the transcript, or to give you edit rights on the recording.';

type Answer = Result<unknown, GraphError>;
type Answers = { me?: Answer; item?: Answer; rights?: Answer; address?: Answer; byte?: Answer; list?: Answer; content?: Answer };
type Run = { readonly result: Answer; readonly requests: ReadonlyArray<string>; readonly transcripts: ReadonlyArray<string> };

const failed = (status: number): Answer => err({ type: 'api_error', status, code: 'x', message: 'as sent' });
const lost: Answer = err({ type: 'network_error', message: 'the connection was lost' });

const run = async (answers: Answers = {}, consent: TranscriptConsent = fakeTranscriptConsent('account-1'), params: Record<string, string> = { url: FILE }): Promise<Run> => {
  const requests: string[] = [];
  const graph = fakeReadGraph({
    get: async (path) => {
      requests.push(path);
      return path.startsWith('/me') ? (answers.me ?? ok({ id: 'account-1' })) : (answers.item ?? ok(VIDEO));
    },
    getBinary: async (path) => {
      requests.push(path);
      return answers.address ?? ok({ '@microsoft.graph.downloadUrl': DOWNLOAD });
    },
    fetchUrl: async (url, options) => {
      requests.push(`${url} ${JSON.stringify(options)}`);
      return answers.byte ?? ok({ firstByte: true });
    },
    getSharePoint: async (host, path) => {
      requests.push(`${host}${path}`);
      if (path.endsWith('/effectiveBasePermissions')) return answers.rights ?? ok({ High: '0', Low: '36' });
      if (path.endsWith('/transcripts')) return answers.list ?? ok({ value: [{ id: 't-en', languageTag: 'en-US' }] });
      return answers.content ?? ok({ entries: [{ speakerDisplayName: 'Alex Martin', startOffset: '00:00:03', text: 'Yes.' }] });
    },
  });
  const result = await createExecuteWithConsent(consent)(graph, params);
  expect(JSON.stringify(result)).not.toContain('tempauth');
  return { result, requests, transcripts: requests.filter((request) => request.includes('/media/transcripts')) };
};

const messageOf = ({ result }: Run): string => (result.ok ? 'no error' : result.error.message);

const expectBlocked = (stopped: Run): void => {
  expect(stopped.transcripts).toEqual([]);
  expect(stopped.result).toMatchObject({ ok: false, error: { type: 'api_error', status: 403, code: 'transcript_download_not_allowed' } });
  expect(messageOf(stopped)).toStartWith(BLOCKED);
};

describe('the order of the checks', () => {
  it('is the word of the user, the recording, the rights, one byte of the video, and only then the transcript', async () => {
    const { result, requests } = await run();
    expect(result.ok).toBe(true);
    expect(requests).toEqual([
      '/me?$select=id',
      `/shares/u!${Buffer.from(FILE).toString('base64url')}/driveItem`,
      '/drives/b!AA%2FA/items/01AAAA?$select=id,webUrl,file,parentReference,sharepointIds',
      `contoso-my.sharepoint.com/personal/alex_contoso_com/_api/web/lists(guid'${IDS.listId}')/items(12)/effectiveBasePermissions`,
      '/drives/b!AA%2FA/items/01AAAA/content',
      `${DOWNLOAD} {"firstByteOnly":true}`,
      'contoso-my.sharepoint.com/_api/v2.1/drives/b!AA%2FA/items/01AAAA/media/transcripts',
      'contoso-my.sharepoint.com/_api/v2.1/drives/b!AA%2FA/items/01AAAA/media/transcripts/t-en/streamContent?format=json',
    ]);
  });
});

describe('the rights on the recording', () => {
  it('stop a person who can only view, or who cannot open the file', async () => {
    // View Only, Read, edit with no open, nothing.
    for (const Low of ['1', '138612833', '4', '32', '0']) {
      const stopped = await run({ rights: ok({ High: '176', Low }) });
      expectBlocked(stopped);
      expect(messageOf(stopped)).toContain('you have no edit rights');
      expect(stopped.requests.join()).not.toContain('/content');
    }
  });

  it('let a person go on who can open and edit, with all other rights or none', async () => {
    for (const Low of ['36', '4294967295', '1011030767']) expect((await run({ rights: ok({ High: '2147483647', Low }) })).result.ok).toBe(true);
  });

  it('are a doubt when the answer cannot be read', async () => {
    const strange = [
      null,
      'yes',
      {},
      { Low: 36 },
      { Low: '' },
      { Low: '0x24' },
      { Low: '-1' },
      { Low: '36.5' },
      { Low: ' 36' },
      { Low: '4294967332' },
      { Low: '99999999999' },
      { value: { Low: '36' } },
    ];
    for (const value of strange) expectBlocked(await run({ rights: ok(value) }));
  });

  it('are a doubt when SharePoint refuses to say them, or Graph does not name the place of the file', async () => {
    for (const status of [302, 400, 401, 403, 404, 500]) {
      const stopped = await run({ rights: failed(status) });
      expectBlocked(stopped);
      expect(messageOf(stopped)).toContain(`HTTP ${status}`);
    }
    expectBlocked(await run({ item: ok({ ...VIDEO, sharepointIds: undefined }) }));
  });
});

describe('the normal download of the recording', () => {
  it('stops the command when it is refused, also for a person who can edit', async () => {
    for (const status of [200, 401, 403, 404, 416, 423, 500]) {
      expectBlocked(await run({ byte: failed(status) }));
      const noAddress = await run({ address: failed(status) });
      expectBlocked(noAddress);
      expect(noAddress.requests.join()).not.toContain('firstByteOnly');
    }
  });

  it('is a doubt when there is no address, or no clear first byte', async () => {
    for (const value of [null, {}, { '@microsoft.graph.downloadUrl': 7 }, { contentBase64: 'AA==' }]) expectBlocked(await run({ address: ok(value) }));
    for (const value of [null, {}, { firstByte: 'yes' }, { firstByte: false }]) expectBlocked(await run({ byte: ok(value) }));
  });
});

describe('the reason of a stop', () => {
  it('is in brackets at the end, one for each check', async () => {
    const refusal = failed(403);
    const own: Answer = err({ type: 'validation_error', message: 'x' });
    for (const [answers, reason] of [
      [{ item: ok({ ...VIDEO, sharepointIds: undefined }) }, 'Microsoft did not name the place of the recording, so your rights on it are not known'],
      [{ rights: refusal }, 'SharePoint did not say your rights on the recording: HTTP 403'],
      [{ rights: own }, 'SharePoint did not say your rights on the recording'],
      [{ rights: ok({}) }, 'the answer of SharePoint about your rights on the recording cannot be read'],
      [{ rights: ok({ Low: '1' }) }, 'you have no edit rights on the recording'],
      [{ address: refusal }, 'the normal download of the video was refused: HTTP 403'],
      [{ address: ok({}) }, 'Microsoft gave no download address for the video'],
      [{ byte: refusal }, 'the normal download of the video did not give its first byte: HTTP 403'],
      [{ byte: ok({}) }, 'the normal download of the video gave no clear answer'],
    ] as const) {
      expect(messageOf(await run(answers))).toBe(`${BLOCKED} (${reason})`);
    }
  });
});

describe('a failure that says nothing about the rights', () => {
  it('stops the command too, in its own words', async () => {
    const signIn: Answer = err({ type: 'auth_failed', message: 'sign in again' });
    for (const failure of [lost, signIn, failed(429), failed(503)]) {
      for (const at of ['rights', 'address', 'byte'] as const) {
        const stopped = await run({ [at]: failure });
        expect(stopped.transcripts).toEqual([]);
        expect(stopped.result).toEqual(failure);
      }
    }
  });
  it('is a doubt when our own request was not accepted', async () => {
    expectBlocked(await run({ rights: err({ type: 'validation_error', message: 'x' }) }));
  });
});

// The SharePoint reader itself asks one more time after a 401, with a new token
// and at the same address (read-graph-sharepoint.test.ts).
describe('a refusal at the address of the transcripts', () => {
  it('ends the command: no other address and no other format', async () => {
    for (const format of ['markdown', 'vtt', 'json']) {
      for (const status of [302, 401, 403, 404, 500]) {
        const params = { url: FILE, format };
        const onList = await run({ list: failed(status) }, undefined, params);
        expect(onList.result.ok).toBe(false);
        expect(onList.transcripts).toHaveLength(1);
        const onContent = await run({ content: failed(status) }, undefined, params);
        expect(onContent.result.ok).toBe(false);
        expect(onContent.transcripts).toHaveLength(2);
        expect(onContent.requests.at(-1)).toBe(onContent.transcripts[1]);
      }
    }
  });
});

describe('the word of the user that the company allows apps', () => {
  it('is needed before any request, and the error says what to ask the IT and that an agent asks the person', async () => {
    const stopped = await run({}, fakeTranscriptConsent());
    expect(stopped.requests).toEqual([]);
    expect(messageOf(stopped)).toStartWith('You did not confirm yet that your company allows apps to read meeting transcripts. So nothing was asked for.');
    expect(stopped.result).toMatchObject({ ok: false, error: { type: 'validation_error', code: 'transcript_access_not_confirmed' } });
    for (const words of ['Ask the IT of your company', 'Transcript API access', '--company-allows-apps yes', 'An AI agent does not confirm this by itself']) {
      expect(messageOf(stopped)).toContain(words);
    }
  });

  it('is not there when its file cannot be read', async () => {
    const stopped = await run({}, fakeTranscriptConsent('account-1', { accountId: async () => err({ type: 'unreadable', message: 'the file is broken' }) }));
    expect(stopped.requests).toEqual([]);
    expect(messageOf(stopped)).toContain('the file is broken');
  });

  it('counts for its own account only, and not when the account is not known', async () => {
    const other = await run({ me: ok({ id: 'account-2' }) });
    expect(messageOf(other)).toContain('another Microsoft account');
    expect((await run({ me: lost })).result).toEqual(lost);
    const runs = [other, await run({ me: lost }), await run({ me: ok({}) }), await run({ me: ok(null) }), await run({ me: ok({ id: '' }) }, fakeTranscriptConsent(''))];
    for (const stopped of runs) {
      expect(stopped.result.ok).toBe(false);
      expect(stopped.requests).toEqual(['/me?$select=id']);
    }
  });

  it('is saved for the signed-in account with yes, taken back with no, and reads no transcript', async () => {
    const consent = fakeTranscriptConsent();
    const yes = await run({}, consent, { companyAllowsApps: 'yes' });
    expect(yes.result).toEqual(ok({ companyAllowsApps: true, file: consent.path() }));
    expect(yes.requests).toEqual(['/me?$select=id']);
    expect(consent.given()).toBe('account-1');
    const no = await run({}, consent, { companyAllowsApps: 'no' });
    expect(no.result).toEqual(ok({ companyAllowsApps: false }));
    expect(no.requests).toEqual([]);
    expect(consent.given()).toBeUndefined();
  });

  it('is not saved together with a recording, with another word, or when the account is not known', async () => {
    const consent = fakeTranscriptConsent();
    const together = await run({}, consent, { url: FILE, companyAllowsApps: 'yes' });
    expect(messageOf(together)).toContain('give --company-allows-apps alone');
    expect(messageOf(await run({}, consent, { companyAllowsApps: 'true' }))).toContain('--company-allows-apps');
    expect((await run({ me: lost }, consent, { companyAllowsApps: 'yes' })).result).toEqual(lost);
    expect((await run({ me: ok({}) }, consent, { companyAllowsApps: 'yes' })).result).toMatchObject({ ok: false, error: { code: 'account_unknown' } });
    expect(consent.given()).toBeUndefined();
  });

  it('says so when it cannot be saved or taken back', async () => {
    const io = async (): Promise<Result<never, ConsentError>> => err({ type: 'io_failed', message: 'the disk is full' });
    for (const companyAllowsApps of ['yes', 'no']) {
      const { result } = await run({}, fakeTranscriptConsent('account-1', { give: io, takeBack: io }), { companyAllowsApps });
      expect(result).toEqual(err({ type: 'validation_error', code: 'transcript_access_not_saved', message: 'the disk is full' }));
    }
  });
});
