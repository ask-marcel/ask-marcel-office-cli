import { describe, expect, it } from 'bun:test';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * copy-drive-item on a small OneDrive: the dry-run shows the item, the folder
 * that gets the copy and the name of the copy, the run starts the copy and
 * waits until OneDrive completes it, and the undo moves the copy to the recycle
 * bin, only while its content did not change. A copy can go to another drive.
 */

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

const codeOf = (answer: Record<string, unknown>): unknown => (answer['error'] as { code?: unknown } | undefined)?.code;

const BEFORE = { itemId: 'file-budget', name: 'budget.xlsx', toId: 'folder-reports', to: 'Reports', copyName: 'budget.xlsx' };

const WEB_URL = 'https://contoso-my.sharepoint.com/personal/user/Documents/';

// A drive whose copy goes to `bodies`, so a test reads the body that the command sent.
const recordingCopies = (graph: WriteGraph, bodies: unknown[]): WriteGraph => ({
  ...graph,
  postAndWait: async (path, body) => {
    bodies.push(body);
    return graph.postAndWait(path, body);
  },
});

describe('the dry-run and the run of copy-drive-item', () => {
  it('shows the item, the folder that gets the copy and the name of the copy, and writes nothing', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }, { dryRun: true })).toEqual({
      dryRun: true,
      command: 'copy-drive-item',
      changes: [{ action: 'copy-drive-item', target: '/me/drive/items/file-budget/copy', before: BEFORE }],
    });
    expect(writes(drive.calls)).toEqual([]);
  });

  it('copies budget.xlsx to Reports, waits for the end, and shows the id and the web URL of the copy', async () => {
    const drive = createDriveStoreFake();
    const bodies: unknown[] = [];
    const answer = await runWrite(recordingCopies(drive.graph, bodies), 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' });
    expect(bodies).toEqual([{ parentReference: { driveId: 'b!me', id: 'folder-reports' }, name: 'budget.xlsx' }]);
    expect(answer).toEqual({
      done: 1,
      skipped: [],
      failed: [],
      runId: RUN_ID,
      changes: [
        {
          action: 'copy-drive-item',
          target: '/me/drive/items/file-budget/copy',
          before: BEFORE,
          after: { itemId: 'copy-1', name: 'budget.xlsx', webUrl: `${WEB_URL}budget.xlsx` },
        },
      ],
    });
    expect(drive.items.get('copy-1')).toMatchObject({ name: 'budget.xlsx', parentId: 'folder-reports', content: 'budget v1' });
  });

  it('copies to a folder of the drive b!team under the name budget 2027.xlsx', async () => {
    const drive = createDriveStoreFake();
    const bodies: unknown[] = [];
    const params = { itemId: 'file-budget', toFolderId: 'folder-reports', toDriveId: 'b!team', name: 'budget 2027.xlsx' };
    const answer = await runWrite(recordingCopies(drive.graph, bodies), 'copy-drive-item', params);
    expect(bodies).toEqual([{ parentReference: { driveId: 'b!team', id: 'folder-reports' }, name: 'budget 2027.xlsx' }]);
    expect(drive.calls).toContain('GET /drives/b!team/items/folder-reports');
    expect(drive.calls).toContain('GET /drives/b!team/items/copy-1');
    expect((answer['changes'] as ReadonlyArray<{ before: unknown }>)[0]?.before).toEqual({ ...BEFORE, copyName: 'budget 2027.xlsx' });
  });
});

describe('the undo of copy-drive-item', () => {
  it('moves the copy to the recycle bin', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }, { journal });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['undone']);
    expect(drive.bin).toEqual(['copy-1']);
    expect(drive.items.has('file-budget')).toBe(true);
  });

  it('keeps the copy when its content changed after the run', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }, { journal });
    drive.edit('copy-1', { cTag: 'c-edited', content: 'budget, edited' });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.',
    ]);
    expect(drive.bin).toEqual([]);
  });
});

describe('the refusals of copy-drive-item', () => {
  it('refuses a name that the folder has already, and names --name', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'root-id' })).toStrictEqual({
      error: { message: 'The folder "root" has an item named "budget.xlsx". Give another --name.', code: 'drive_name_exists', source: 'validation' },
    });
    expect(writes(drive.calls)).toEqual([]);
  });

  it('refuses a --to-folder-id that is a file, the root folder, and a --name that OneDrive does not accept', async () => {
    const drive = createDriveStoreFake();
    expect(codeOf(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'file-notes' }))).toBe('drive_item_not_a_folder');
    expect(codeOf(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'root-id', toFolderId: 'folder-reports' }))).toBe('drive_item_is_root');
    expect(codeOf(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', name: 'a|b' }))).toBe('drive_name_invalid');
    expect(codeOf(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', toDriveId: 'b!x/../y' }))).toBe('invalid_id');
    expect(writes(drive.calls)).toEqual([]);
  });
});

describe('a copy that OneDrive does not complete', () => {
  it('says that OneDrive continues a copy that passed the deadline, and that the run has no undo for it', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    const slow: WriteGraph = {
      ...drive.graph,
      postAndWait: async () => err({ type: 'api_error', status: 504, code: 'long_action_still_running', message: 'Graph did not complete the action in 60 s.' }),
    };
    expect(await runWrite(slow, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }, { journal })).toStrictEqual({
      error: {
        message:
          'OneDrive did not complete the copy in 60 s. It continues the copy, but this run has no undo for it. Look in the folder "Reports" in some minutes, and move the copy to the recycle bin by hand if you do not want it.',
        code: 'long_action_still_running',
        source: 'graph',
      },
    });
    expect(journal.records.size).toBe(0);
  });

  it('gives the error of the monitor when the copy failed', async () => {
    const drive = createDriveStoreFake();
    const failed: WriteGraph = { ...drive.graph, postAndWait: async () => err({ type: 'api_error', status: 500, code: 'quotaLimitReached', message: 'The drive is full.' }) };
    expect(await runWrite(failed, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' })).toStrictEqual({
      error: { message: 'The drive is full.', code: 'quotaLimitReached', source: 'graph' },
    });
  });
});
