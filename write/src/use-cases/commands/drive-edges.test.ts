import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * The edges of the OneDrive commands: a replace with no version to restore, an
 * undo of a file that is gone, a run journal that a person edited, a file of
 * the same name that another writer put after the plan, and a parent that is
 * a file.
 */

const disk = createLocalBytesFake({ './report.pdf': utf8Bytes('report'), './budget.xlsx': utf8Bytes('budget v2') });

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

describe('the edges of the OneDrive commands', () => {
  it('refuses to replace budget.xlsx when OneDrive gives no version of it that the undo could restore', async () => {
    const drive = createDriveStoreFake();
    drive.edit('file-budget', { versions: [] });
    const answer = await runWrite(drive.graph, 'upload-drive-file', { file: './budget.xlsx', replace: 'true' }, { files: disk });
    expect((answer['error'] as { code?: unknown }).code).toBe('drive_file_no_version');
    expect(writes(drive.calls)).toEqual([]);
  });

  it('says that the new file is missing in the undo when it was deleted after the run', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'upload-drive-file', { file: './report.pdf' }, { journal, files: disk });
    drive.items.delete('file-1');
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['missing: The item is no longer there, so there is nothing to undo.']);
  });

  it('refuses a drive id of the run journal that could change the path, and sends nothing to OneDrive', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    journal.records.set(RUN_ID, {
      version: 1,
      runId: RUN_ID,
      command: 'upload-drive-file',
      startedAt: '2026-11-18T09:05:07.000Z',
      changes: [
        { action: 'upload-drive-file', target: '/x', before: {}, after: {}, undo: { kind: 'delete-uploaded-drive-file', data: { drive: 'b!x/..', itemId: 'file-1', cTag: 'c2' } } },
      ],
    });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'failed: The run journal names an id that is not a Graph id, or data that this CLI did not write, so this undo does not run.',
    ]);
    expect(drive.calls).toEqual([]);
  });

  it('passes over the upload of report.pdf when another writer put a file of that name after the plan', async () => {
    const drive = createDriveStoreFake();
    let reads = 0;
    const get = drive.graph.get;
    const graph = {
      ...drive.graph,
      get: async (path: string): ReturnType<typeof get> => {
        if (path === '/me/drive/root:/report.pdf') reads += 1;
        if (reads === 2) drive.items.set('file-other', { id: 'file-other', name: 'report.pdf', parentId: 'root-id', kind: 'file', cTag: 'c9', content: 'theirs', versions: [] });
        return get(path);
      },
    };
    const answer = await runWrite(graph, 'upload-drive-file', { file: './report.pdf' }, { files: disk });
    expect(answer['done']).toBe(0);
    expect(answer['skipped']).toEqual([
      {
        target: '/me/drive/root:/report.pdf',
        before: { folderId: 'root-id', folder: 'root', name: 'report.pdf', size: '6' },
        reason: 'The item changed after the plan, so this run passes over it. Run the command again to see it as it is now.',
      },
    ]);
    expect(writes(drive.calls)).toEqual([]);
    expect(drive.items.get('file-other')?.content).toBe('theirs');
  });

  it('refuses a --parent-id that is a file', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'create-drive-folder', { name: 'Q4', parentId: 'file-notes' });
    expect((answer['error'] as { code?: unknown }).code).toBe('drive_item_not_a_folder');
    expect(writes(drive.calls)).toEqual([]);
  });
});
