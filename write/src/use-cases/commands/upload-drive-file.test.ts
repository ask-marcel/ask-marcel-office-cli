import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * upload-drive-file on a small OneDrive: the dry-run shows the folder, the
 * name and the size and writes nothing, the run puts the file with one PUT,
 * and the undo moves a new file to the recycle bin, or gives a replaced file
 * its previous version back, only while nobody changed the file.
 */

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

const disk = createLocalBytesFake({ './report.pdf': utf8Bytes('report'), './budget.xlsx': utf8Bytes('budget v2') });

const WEB_URL = 'https://contoso-my.sharepoint.com/personal/user/Documents/';

describe('the dry-run of upload-drive-file', () => {
  it('shows the folder, the name and the size of report.pdf, says that it replaces nothing, and writes nothing', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf' }, { dryRun: true, files: disk })).toEqual({
      dryRun: true,
      command: 'upload-drive-file',
      changes: [{ action: 'upload-drive-file', target: '/me/drive/root:/report.pdf', before: { folderId: 'root-id', folder: 'root', name: 'report.pdf', size: '6' } }],
    });
    expect(writes(drive.calls)).toEqual([]);
  });

  it('shows the target in the folder Reports of the drive b!abc', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf', driveId: 'b!abc', folderId: 'folder-reports' }, { dryRun: true, files: disk });
    expect(answer['changes']).toEqual([
      {
        action: 'upload-drive-file',
        target: '/drives/b!abc/items/folder-reports:/report.pdf',
        before: { folderId: 'folder-reports', folder: 'Reports', name: 'report.pdf', size: '6' },
      },
    ]);
  });
});

describe('the run of upload-drive-file', () => {
  it('puts report.pdf in the root of my OneDrive with one PUT, and shows the id and the web URL of the new file', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf' }, { journal, files: disk });
    expect(writes(drive.calls)).toEqual(['PUT /me/drive/root:/report.pdf']);
    expect(answer).toEqual({
      done: 1,
      skipped: [],
      failed: [],
      runId: RUN_ID,
      changes: [
        {
          action: 'upload-drive-file',
          target: '/me/drive/root:/report.pdf',
          before: { folderId: 'root-id', folder: 'root', name: 'report.pdf', size: '6' },
          after: { itemId: 'file-1', webUrl: `${WEB_URL}report.pdf`, size: '6' },
        },
      ],
    });
    expect(drive.items.get('file-1')).toMatchObject({ name: 'report.pdf', parentId: 'root-id', content: 'report' });
  });

  it('with --replace true, replaces budget.xlsx and records the id of its previous version', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './budget.xlsx', replace: 'true' }, { files: disk });
    expect(answer['changes']).toEqual([
      {
        action: 'upload-drive-file',
        target: '/me/drive/root:/budget.xlsx',
        before: { folderId: 'root-id', folder: 'root', name: 'budget.xlsx', size: '9', replaces: 'file-budget', previousVersion: '1.0' },
        after: { itemId: 'file-budget', webUrl: `${WEB_URL}budget.xlsx`, size: '9' },
      },
    ]);
    expect(drive.items.get('file-budget')?.content).toBe('budget v2');
  });
});

describe('the undo of upload-drive-file', () => {
  it('moves the new file to the recycle bin when nobody changed it', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf' }, { journal, files: disk });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['undone']);
    expect(drive.bin).toEqual(['file-1']);
    expect(writes(drive.calls)).toEqual(['PUT /me/drive/root:/report.pdf', 'DELETE /me/drive/items/file-1']);
  });

  it('keeps the new file when its content changed after the upload', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf' }, { journal, files: disk });
    drive.edit('file-1', { cTag: 'c-edited', content: 'report, edited in Word' });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.',
    ]);
    expect(drive.items.has('file-1')).toBe(true);
    expect(drive.bin).toEqual([]);
  });

  it('brings back the previous version of budget.xlsx after a replace', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'upload-drive-file', { file: './budget.xlsx', replace: 'true' }, { journal, files: disk });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['undone']);
    expect(drive.items.get('file-budget')?.content).toBe('budget v1');
    expect(writes(drive.calls)).toEqual(['PUT /me/drive/root:/budget.xlsx', 'POST /me/drive/items/file-budget/versions/1.0/restoreVersion']);
  });
});
