import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';
import { commands } from './write-commands.ts';

/*
 * What the OneDrive commands do when OneDrive fails or answers in a shape that
 * this CLI cannot read, what their undo does to an item that changed after the
 * run, and what their docs say of the undo.
 */

const disk = createLocalBytesFake({ './report.pdf': utf8Bytes('report'), './budget.xlsx': utf8Bytes('budget v2') });

const BOOM = { type: 'api_error' as const, status: 500, message: 'OneDrive is down.' };

const GRAPH_FAILURE = { error: { message: 'OneDrive is down.', source: 'graph' } };

const UNREADABLE = { error: { message: 'Graph gave a drive item in a shape that this CLI cannot read.', source: 'validation' } };

const CHANGED = 'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.';

const BAD_JOURNAL = 'failed: The run journal names an id that is not a Graph id, or data that this CLI did not write, so this undo does not run.';

const failingAt = (key: string): ReturnType<typeof createDriveStoreFake> => {
  const drive = createDriveStoreFake();
  drive.failures.set(key, BOOM);
  return drive;
};

const withAnswer = (graph: WriteGraph, member: 'put' | 'post', answer: unknown): WriteGraph => ({ ...graph, [member]: async () => ok(answer) });

describe('the OneDrive commands when OneDrive fails', () => {
  it('pass on a failed read of the folder, of the name in it, and of the versions of the file to replace', async () => {
    const runs = [
      runWrite(failingAt('GET /me/drive/root').graph, 'upload-drive-file', { file: './report.pdf' }, { files: disk }),
      runWrite(failingAt('GET /me/drive/root:/report.pdf').graph, 'upload-drive-file', { file: './report.pdf' }, { files: disk }),
      runWrite(failingAt('GET /me/drive/items/file-budget/versions').graph, 'upload-drive-file', { file: './budget.xlsx', replace: 'true' }, { files: disk }),
      runWrite(failingAt('GET /me/drive/items/folder-reports').graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' }),
      runWrite(failingAt('GET /me/drive/items/folder-reports:/Q4').graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' }),
      runWrite(failingAt('POST /me/drive/items/folder-reports/children').graph, 'create-drive-folder', { name: 'Q4', parentId: 'folder-reports' }),
    ];
    expect(await Promise.all(runs)).toStrictEqual(Array.from({ length: 6 }, () => GRAPH_FAILURE));
  });

  it('refuse to replace a file whose versions come in a shape that this CLI cannot read', async () => {
    const drive = createDriveStoreFake();
    const get = drive.graph.get;
    const graph: WriteGraph = { ...drive.graph, get: async (path) => (path.endsWith('/versions') ? ok({ value: [{ id: 5 }] }) : get(path)) };
    expect(await runWrite(graph, 'upload-drive-file', { file: './budget.xlsx', replace: 'true' }, { files: disk })).toStrictEqual({
      error: { message: 'The file "budget.xlsx" has no version that the undo could restore, so it is not replaced.', code: 'drive_file_no_version', source: 'validation' },
    });
  });

  it('say that the answer of the PUT or of the POST has no id they can read', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(withAnswer(drive.graph, 'put', { name: 'report.pdf' }), 'upload-drive-file', { file: './report.pdf' }, { files: disk })).toStrictEqual(UNREADABLE);
    expect(await runWrite(withAnswer(drive.graph, 'post', { name: 'Q4' }), 'create-drive-folder', { name: 'Q4' })).toStrictEqual(UNREADABLE);
  });

  it('record an empty web URL and an empty cTag when the answer of the PUT has none', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    const answer = await runWrite(withAnswer(drive.graph, 'put', { id: 'file-9', name: 'report.pdf' }), 'upload-drive-file', { file: './report.pdf' }, { journal, files: disk });
    expect((answer['changes'] as ReadonlyArray<{ after: unknown }>)[0]?.after).toStrictEqual({ itemId: 'file-9', webUrl: '', size: '6' });
    expect((journal.records.get(RUN_ID) as { changes: ReadonlyArray<{ undo: unknown }> }).changes[0]?.undo).toStrictEqual({
      kind: 'delete-uploaded-drive-file',
      data: { drive: 'me', itemId: 'file-9', cTag: '' },
    });
  });
});

describe('the undo of the OneDrive commands on an item that changed', () => {
  it('keeps budget.xlsx as it is when somebody saved it after the replace', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'upload-drive-file', { file: './budget.xlsx', replace: 'true' }, { journal, files: disk });
    drive.edit('file-budget', { cTag: 'c-saved', content: 'budget v3' });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([CHANGED]);
    expect(drive.items.get('file-budget')?.content).toBe('budget v3');
  });

  it('keeps the folder Q4 when it was renamed, or when it is no longer a folder', async () => {
    for (const edit of [{ name: 'Q4 final' }, { kind: 'file' as const }]) {
      const drive = createDriveStoreFake();
      const journal = createRunJournalFake();
      await runWrite(drive.graph, 'create-drive-folder', { name: 'Q4' }, { journal });
      drive.edit('folder-1', edit);
      expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([CHANGED]);
      expect(drive.bin).toEqual([]);
    }
  });

  it('refuses a version id of the run journal that is not one, before any call', async () => {
    for (const versionId of ['x/1.0', '1.0/x']) {
      const drive = createDriveStoreFake();
      const journal = createRunJournalFake();
      const undo = { kind: 'restore-drive-file-version', data: { drive: 'me', itemId: 'file-budget', cTag: 'c1', versionId } };
      journal.records.set(RUN_ID, {
        version: 1,
        runId: RUN_ID,
        command: 'upload-drive-file',
        startedAt: '2026-11-18T09:05:07.000Z',
        changes: [{ action: 'upload-drive-file', target: '/x', before: {}, after: {}, undo }],
      });
      expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([BAD_JOURNAL]);
      expect(drive.calls).toEqual([]);
    }
  });
});

describe('the docs of the OneDrive commands', () => {
  it('say what the undo of each one does', () => {
    expect([commands['upload-drive-file']?.meta.undo, commands['create-drive-folder']?.meta.undo]).toStrictEqual([
      'moves a new file to the recycle bin, or restores the previous version of a replaced file, only if its content did not change after the run',
      'moves the folder to the recycle bin, only while it is empty and has its name',
    ]);
  });
});
