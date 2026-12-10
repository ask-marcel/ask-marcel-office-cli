import { describe, expect, it } from 'bun:test';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * create-drive-folder on a small OneDrive: the dry-run shows the parent and
 * the name and makes nothing, the run makes the folder with one POST that
 * fails on a name conflict, and the undo deletes the folder only while it is
 * empty. A name that the parent has already is refused.
 */

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

describe('create-drive-folder', () => {
  it('shows the parent Reports and the name Q4 in the dry-run, and makes nothing', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' }, { dryRun: true })).toEqual({
      dryRun: true,
      command: 'create-drive-folder',
      changes: [{ action: 'create-drive-folder', target: '/me/drive/items/folder-reports/children', before: { parentId: 'folder-reports', parent: 'Reports', name: 'Q4' } }],
    });
    expect(writes(drive.calls)).toEqual([]);
  });

  it('makes Q4 in Reports with one POST that fails on a name conflict, and shows its id', async () => {
    const drive = createDriveStoreFake();
    const bodies: unknown[] = [];
    const post = drive.graph.post;
    const graph = {
      ...drive.graph,
      post: async (path: string, body: unknown): ReturnType<typeof post> => {
        bodies.push(body);
        return post(path, body);
      },
    };
    const answer = await runWrite(graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' });
    expect(writes(drive.calls)).toEqual(['POST /me/drive/items/folder-reports/children']);
    expect(bodies).toEqual([{ name: 'Q4', folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }]);
    expect(answer).toEqual({
      done: 1,
      skipped: [],
      failed: [],
      runId: RUN_ID,
      changes: [
        {
          action: 'create-drive-folder',
          target: '/me/drive/items/folder-reports/children',
          before: { parentId: 'folder-reports', parent: 'Reports', name: 'Q4' },
          after: { folderId: 'folder-1', name: 'Q4' },
        },
      ],
    });
    expect(drive.items.get('folder-1')).toMatchObject({ name: 'Q4', parentId: 'folder-reports', kind: 'folder' });
  });

  it('deletes the empty folder Q4 in the undo', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' }, { journal });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual(['undone']);
    expect(drive.bin).toEqual(['folder-1']);
  });

  it('keeps Q4 in the undo when it holds a file', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' }, { journal });
    drive.items.set('file-q4', { id: 'file-q4', name: 'plan.docx', parentId: 'folder-1', kind: 'file', cTag: 'c1', content: 'plan', versions: [] });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.',
    ]);
    expect(drive.items.has('folder-1')).toBe(true);
  });

  it('refuses Reports at the root, because the root has a folder of that name', async () => {
    const drive = createDriveStoreFake();
    const answer = await runWrite(drive.graph, 'create-drive-folder', { name: 'reports' });
    expect((answer['error'] as { code?: unknown }).code).toBe('drive_name_exists');
    expect(writes(drive.calls)).toEqual([]);
  });
});
