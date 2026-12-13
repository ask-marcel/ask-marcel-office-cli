import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * rename-drive-item on a small OneDrive: the dry-run shows the item, its
 * folder and the new name and writes nothing, the run sends one PATCH of the
 * name, and the undo gives the item its old name back, only while it has the
 * name of the run.
 */

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

const codeOf = (answer: Record<string, unknown>): unknown => (answer['error'] as { code?: unknown } | undefined)?.code;

const BEFORE = { itemId: 'file-notes', name: 'notes.txt', parentId: 'root-id', parent: 'root', newName: 'minutes.txt' };

describe('the dry-run and the run of rename-drive-item', () => {
  it('shows the item, its folder and the new name, and writes nothing', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' }, { dryRun: true })).toEqual({
      dryRun: true,
      command: 'rename-drive-item',
      changes: [{ action: 'rename-drive-item', target: '/me/drive/items/file-notes', before: BEFORE }],
    });
    expect(writes(drive.calls)).toEqual([]);
  });

  it('renames notes.txt to minutes.txt with one PATCH of the name', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' });
    expect(writes(drive.calls)).toEqual(['PATCH /me/drive/items/file-notes']);
    expect(answer).toEqual({
      done: 1,
      skipped: [],
      failed: [],
      runId: RUN_ID,
      changes: [{ action: 'rename-drive-item', target: '/me/drive/items/file-notes', before: BEFORE, after: { itemId: 'file-notes', name: 'minutes.txt' } }],
    });
    expect(drive.items.get('file-notes')?.name).toBe('minutes.txt');
  });
});

describe('the undo of rename-drive-item', () => {
  it('gives the item its old name back', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' }, { journal });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['undone']);
    expect(drive.items.get('file-notes')?.name).toBe('notes.txt');
    expect(writes(drive.calls)).toEqual(['PATCH /me/drive/items/file-notes', 'PATCH /me/drive/items/file-notes']);
  });

  it('passes over the item when somebody renamed it again after the run', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' }, { journal });
    drive.edit('file-notes', { name: 'minutes-final.txt' });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.',
    ]);
    expect(drive.items.get('file-notes')?.name).toBe('minutes-final.txt');
  });
});

describe('the refusals of rename-drive-item', () => {
  it('passes over an item that has the name already', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'notes.txt' }, { dryRun: true });
    expect(answer).toEqual({
      dryRun: true,
      command: 'rename-drive-item',
      changes: [],
      skipped: [{ target: '/me/drive/items/file-notes', before: { itemId: 'file-notes', name: 'notes.txt' }, reason: 'The item has this name already.' }],
    });
  });

  it('refuses a name that another item of the folder has, and accepts a change of case only', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'Budget.xlsx' })).toStrictEqual({
      error: { message: 'The folder "root" has an item named "budget.xlsx". Give another --name.', code: 'drive_name_exists', source: 'validation' },
    });
    expect(writes(drive.calls)).toEqual([]);
    await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'Notes.txt' });
    expect(drive.items.get('file-notes')?.name).toBe('Notes.txt');
  });

  it('refuses a name that OneDrive does not accept, before any call', async () => {
    const drive = createDriveStoreFake();
    expect(codeOf(await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'a:b' }))).toBe('drive_name_invalid');
    expect(drive.calls).toEqual([]);
  });

  it('refuses the root folder of the drive', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'rename-drive-item', { itemId: 'root-id', name: 'Top' })).toStrictEqual({
      error: { message: '--item-id: this is the root folder of the drive. Give the id of a file or of a folder in the drive.', code: 'drive_item_is_root', source: 'validation' },
    });
  });
});
