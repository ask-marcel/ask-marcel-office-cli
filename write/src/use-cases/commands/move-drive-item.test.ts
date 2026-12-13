import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * move-drive-item on a small OneDrive: the dry-run shows the item, the folder
 * it leaves and the folder it goes to, the run sends one PATCH of the parent,
 * and the undo moves the item back, only while it is in that folder with its
 * name. A move stays in one drive: Graph does not move an item to another one.
 */

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

const BEFORE = { itemId: 'file-notes', name: 'notes.txt', fromId: 'root-id', from: 'root', toId: 'folder-reports', to: 'Reports' };

const refusal = (code: string, message: string): Record<string, unknown> => ({ error: { message, code, source: 'validation' } });

describe('the dry-run and the run of move-drive-item', () => {
  it('shows the item, the folder it leaves and the folder it goes to, and writes nothing', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' }, { dryRun: true })).toEqual({
      dryRun: true,
      command: 'move-drive-item',
      changes: [{ action: 'move-drive-item', target: '/me/drive/items/file-notes', before: BEFORE }],
    });
    expect(writes(drive.calls)).toEqual([]);
  });

  it('moves notes.txt to Reports with one PATCH of the parent', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' });
    expect(writes(drive.calls)).toEqual(['PATCH /me/drive/items/file-notes']);
    expect(answer).toEqual({
      done: 1,
      skipped: [],
      failed: [],
      runId: RUN_ID,
      changes: [{ action: 'move-drive-item', target: '/me/drive/items/file-notes', before: BEFORE, after: { itemId: 'file-notes', folderId: 'folder-reports' } }],
    });
    expect(drive.items.get('file-notes')?.parentId).toBe('folder-reports');
  });
});

describe('the undo of move-drive-item', () => {
  it('moves the item back to the folder it left', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' }, { journal });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['undone']);
    expect(drive.items.get('file-notes')?.parentId).toBe('root-id');
  });

  it('passes over the item when somebody moved it again after the run', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' }, { journal });
    drive.edit('file-notes', { parentId: 'root-id' });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.',
    ]);
    expect(writes(drive.calls)).toEqual(['PATCH /me/drive/items/file-notes']);
  });
});

describe('the refusals of move-drive-item', () => {
  it('refuses a --to-folder-id that is a file', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'folder-reports', toFolderId: 'file-notes' })).toStrictEqual(
      refusal('drive_item_not_a_folder', '--to-folder-id: the item "notes.txt" is a file, not a folder. Give the id of a folder.')
    );
  });

  it('refuses a move to a folder that has an item of the same name', async () => {
    const drive = createDriveStoreFake();
    drive.items.set('file-old-notes', { id: 'file-old-notes', name: 'Notes.TXT', parentId: 'folder-reports', kind: 'file', cTag: 'c1', content: 'old', versions: [] });
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' })).toStrictEqual(
      refusal('drive_name_exists', 'The folder "Reports" has an item named "Notes.TXT". Rename one of the two items first, or give another --to-folder-id.')
    );
    expect(writes(drive.calls)).toEqual([]);
  });

  it('refuses the root folder of the drive', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'root-id', toFolderId: 'folder-reports' })).toMatchObject({ error: { code: 'drive_item_is_root' } });
  });

  it('passes over an item that is in that folder already', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'root-id' }, { dryRun: true });
    expect(answer['changes']).toEqual([]);
    expect(answer['skipped']).toEqual([
      { target: '/me/drive/items/file-notes', before: { itemId: 'file-notes', name: 'notes.txt' }, reason: 'The item is in that folder already.' },
    ]);
  });

  it('gives the error of OneDrive when it refuses the move', async () => {
    const drive = createDriveStoreFake();
    drive.failures.set('PATCH /me/drive/items/file-notes', { type: 'api_error', status: 400, message: 'The item cannot be moved there.' });
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' })).toStrictEqual({
      error: { message: 'The item cannot be moved there.', source: 'graph' },
    });
    expect(drive.items.get('file-notes')?.parentId).toBe('root-id');
  });
});
