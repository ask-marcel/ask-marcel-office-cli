import { describe, expect, it } from 'bun:test';
import { parseRecordingLink } from './recording-link.ts';

// The forms of a link to a Teams meeting recording, and the file each one
// names. A pure parser with real branches, so it is tested on its own.

const ONEDRIVE = 'https://contoso-my.sharepoint.com';
const FILE = `${ONEDRIVE}/personal/alex_contoso_com/Documents/Recordings/Weekly%20sync.mp4`;
const FILE_ID = '%2Fpersonal%2Falex%5Fcontoso%5Fcom%2FDocuments%2FRecordings%2FWeekly%20sync%2Emp4';

const refusal = (url: string): { readonly code?: string; readonly message: string } => {
  const parsed = parseRecordingLink(url);
  if (parsed.ok) throw new Error('expected a refusal');
  expect(parsed.error.type).toBe('validation_error');
  return parsed.error;
};

const urlOf = (url: string): unknown => {
  const parsed = parseRecordingLink(url);
  return parsed.ok ? parsed.value : parsed.error;
};

describe('a link to a meeting recording', () => {
  it('is kept as it is for the .mp4 file link of a chat and for a sharing link', () => {
    for (const url of [FILE, `${ONEDRIVE}/:v:/g/personal/alex_contoso_com/EaBcD123?e=xyz`, `${ONEDRIVE}/_layouts/15/stream.aspx.mp4`])
      expect(urlOf(url)).toEqual({ kind: 'url', url });
  });

  it('gives the address of the file for the Stream page of a OneDrive, and drops its other parameters', () => {
    expect(urlOf(`${ONEDRIVE}/personal/alex_contoso_com/_layouts/15/stream.aspx?id=${FILE_ID}&referrer=StreamWebApp&nav=abc`)).toEqual({ kind: 'url', url: FILE });
  });

  it('gives the address of the file for the Stream page of a team site, whose recording is in a channel folder', () => {
    const id = encodeURIComponent('/sites/Project X/Shared Documents/General/Recordings/Réunion #1.mp4');
    expect(urlOf(`https://contoso.sharepoint.com/sites/ProjectX/_layouts/15/Stream.aspx?id=${id}`)).toEqual({
      kind: 'url',
      url: 'https://contoso.sharepoint.com/sites/Project%20X/Shared%20Documents/General/Recordings/R%C3%A9union%20%231.mp4',
    });
  });

  it('gives the address of the file for the OneDrive page that shows it', () => {
    expect(urlOf(`${ONEDRIVE}/personal/alex_contoso_com/_layouts/15/onedrive.aspx?id=${FILE_ID}&parent=%2Fpersonal`)).toEqual({ kind: 'url', url: FILE });
  });

  it('is found in a Teams recap link written in any case, or with a slash at the end', () => {
    for (const path of ['/l/meetingRecap', '/l/meetingrecap/'])
      expect(urlOf(`https://teams.microsoft.com${path}?fileUrl=${encodeURIComponent(FILE)}`)).toEqual({ kind: 'url', url: FILE });
  });

  it('is refused for a Stream page that names no file, or names one that is not a path of the site', () => {
    for (const query of ['', '?referrer=abc', '?id=', '?id=https%3A%2F%2Fevil.example%2Fx.mp4']) {
      const error = refusal(`${ONEDRIVE}/personal/alex_contoso_com/_layouts/15/stream.aspx${query}`);
      expect(error.code).toBe('recording_link_without_file');
      expect(error.message).toContain('Copy link');
    }
  });

  it('gives the file that a Teams recap link names, on both Teams hosts, the Stream page form included', () => {
    for (const host of ['teams.microsoft.com', 'teams.cloud.microsoft']) {
      expect(urlOf(`https://${host}/l/meetingrecap?threadId=19%3Aabc&fileUrl=${encodeURIComponent(FILE)}`)).toEqual({ kind: 'url', url: FILE });
    }
    const stream = `${ONEDRIVE}/personal/alex_contoso_com/_layouts/15/stream.aspx?id=${FILE_ID}`;
    expect(urlOf(`https://teams.microsoft.com/l/meetingrecap?fileUrl=${encodeURIComponent(stream)}`)).toEqual({ kind: 'url', url: FILE });
  });

  it('gives the drive and the item that a Teams recap link names when it has no file address', () => {
    expect(urlOf('https://teams.microsoft.com/l/meetingrecap?driveId=b!AAAA&driveItemId=01AAAA')).toEqual({ kind: 'ids', driveId: 'b!AAAA', itemId: '01AAAA' });
  });

  it('is refused for a Teams recap link that names no recording, or one address outside SharePoint, with the way to get a good link', () => {
    for (const query of ['?threadId=19%3Aabc', '?driveId=b!AAAA', '?driveItemId=01AAAA', '?fileUrl=not-a-url', '?fileUrl=https%3A%2F%2Fevil.example%2Fx.mp4']) {
      const error = refusal(`https://teams.microsoft.com/l/meetingrecap${query}`);
      expect(error.code).toBe('recording_link_without_file');
      expect(error.message).toContain('open the recording');
    }
  });

  it('is refused for a Teams recap link whose drive or item is empty', () => {
    for (const query of ['?driveId=&driveItemId=', '?driveId=b!AAAA&driveItemId=', '?driveId=&driveItemId=01AAAA']) {
      expect(refusal(`https://teams.microsoft.com/l/meetingrecap${query}`).code).toBe('recording_link_without_file');
    }
  });

  it('is refused on any other host, on any other Teams page and with no TLS, and the error does not repeat the link', () => {
    for (const url of [
      'https://example.com/secret-name.mp4',
      'https://contoso.sharepoint.com.evil.example/secret-name.mp4',
      'https://1drv.ms/v/secret-name',
      'https://teams.microsoft.com/l/message/secret-name',
      'https://teams.microsoft.com/l/meetingrecap/secret-name',
      'https://teams.microsoft.com/x/l/meetingrecap?fileUrl=secret-name',
      'https://example.com/l/meetingrecap?driveId=secret-name&driveItemId=01',
      `${ONEDRIVE.replace('https', 'http')}/secret-name.mp4`,
    ]) {
      const error = refusal(url);
      expect(error.code).toBe('not_a_recording_link');
      expect(error.message).not.toContain('secret-name');
    }
  });
});
