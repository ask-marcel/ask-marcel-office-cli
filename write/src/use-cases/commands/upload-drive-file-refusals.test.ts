import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { LocalFileReader } from '@ask-marcel/office-core/use-cases/commands/read-local-file.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { runWrite } from '../../test-helpers/run-write.ts';

/*
 * What upload-drive-file refuses before any write: a name that the folder has
 * already (without --replace true), a folder id that is a file, a name that
 * OneDrive does not accept, a drive id that could change the path, a local
 * file above 150 MB, and a replace of a folder.
 */

const disk = createLocalBytesFake({ './report.pdf': utf8Bytes('report'), './budget.xlsx': utf8Bytes('budget v2'), './Reports': utf8Bytes('x') });

const codeOf = (answer: Record<string, unknown>): unknown => (answer['error'] as { code?: unknown } | undefined)?.code;

const messageOf = (answer: Record<string, unknown>): string => String((answer['error'] as { message?: unknown } | undefined)?.message);

describe('the refusals of upload-drive-file', () => {
  it('refuses budget.xlsx, which the folder has already, and names --replace true', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './budget.xlsx' }, { files: disk });
    expect(codeOf(answer)).toBe('drive_file_exists');
    expect(messageOf(answer)).toContain('--replace true');
    expect(drive.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
  });

  it('refuses a --folder-id that is a file', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf', folderId: 'file-notes' }, { files: disk });
    expect(codeOf(answer)).toBe('drive_item_not_a_folder');
  });

  it('refuses the name report?.pdf, which OneDrive does not accept, before any call', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf', name: 'report?.pdf' }, { files: disk });
    expect(codeOf(answer)).toBe('drive_name_invalid');
    expect(drive.calls).toEqual([]);
  });

  it('refuses the drive id b!abc/../x, before any call', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf', driveId: 'b!abc/../x' }, { files: disk });
    expect(codeOf(answer)).toBe('invalid_id');
    expect(drive.calls).toEqual([]);
  });

  it('refuses a local file of more than 150 MB', async () => {
    const drive = createDriveStoreFake();
    const large: LocalFileReader = { stat: async () => ok({ kind: 'file', size: 150_000_001 }), readBytes: async () => ok(new Uint8Array(0)) };
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './video.mp4' }, { files: large });
    expect(codeOf(answer)).toBe('local_file_too_large');
    expect(drive.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
  });

  it('refuses --replace true when the name is a folder', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './Reports', replace: 'true' }, { files: disk });
    expect(codeOf(answer)).toBe('drive_name_is_folder');
    expect(drive.calls.filter((call) => !call.startsWith('GET'))).toEqual([]);
  });
});
