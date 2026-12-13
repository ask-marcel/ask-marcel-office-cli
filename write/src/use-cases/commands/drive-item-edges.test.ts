import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import type { DriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { RUN_ID, runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';
import { commands } from './write-commands.ts';

/*
 * The edges of rename-drive-item, move-drive-item and copy-drive-item: an item
 * that changes between the plan and the write, the text of each refusal of an
 * option, a name from Graph that OneDrive does not accept, a copy whose answers
 * miss a field, a read that fails, and what the docs say of the undo.
 */

const writes = (calls: ReadonlyArray<string>): ReadonlyArray<string> => calls.filter((call) => !call.startsWith('GET'));

const CHANGED = 'The item changed after the plan, so this run passes over it. Run the command again to see it as it is now.';

const GONE = 'The item is no longer there: it was moved or deleted after the plan.';

const BOOM = { type: 'api_error' as const, status: 500, message: 'OneDrive is down.' };

const GRAPH_FAILURE = { error: { message: 'OneDrive is down.', source: 'graph' } };

const badId = (what: string, shown: string): Record<string, unknown> => ({
  error: {
    message: `${what}: "${shown}" is not the id of a drive or of a drive item. Such an id has only letters, digits, "_", "-", "=" and "!", as list-drives, list-folder-files and get-drive-item return it.`,
    code: 'invalid_id',
    source: 'validation',
  },
});

const badName = (what: string, shown: string): Record<string, unknown> => ({
  error: {
    message: `${what}: OneDrive cannot keep an item of the name "${shown}". Use a name of 1 to 255 characters, with no " * : < > ? / \\ |, no space at the start or the end, and no "." at the end.`,
    code: 'drive_name_invalid',
    source: 'validation',
  },
});

// A drive whose second GET of `path` (the read again before the write) first runs `change`.
const changingAt = (drive: DriveStoreFake, path: string, change: () => void): WriteGraph => {
  let reads = 0;
  return {
    ...drive.graph,
    get: async (asked, headers) => {
      if (asked === path) reads += 1;
      if (asked === path && reads === 2) change();
      return drive.graph.get(asked, headers);
    },
  };
};

// A drive that answers `answer` to a GET of `path`.
const answeringAt = (graph: WriteGraph, path: string, answer: unknown): WriteGraph => ({
  ...graph,
  get: async (asked, headers) => (asked === path ? ok(answer) : graph.get(asked, headers)),
});

const NOTES = '/me/drive/items/file-notes';

const skippedOf = (answer: Record<string, unknown>): unknown => (answer['skipped'] as ReadonlyArray<{ reason: string }> | undefined)?.map((item) => item.reason);

describe('an item that changes between the plan and the write', () => {
  it('passes over a rename when somebody renamed the item before the write', async () => {
    const drive = createDriveStoreFake();
    const graph = changingAt(drive, NOTES, () => drive.edit('file-notes', { name: 'notes-2.txt' }));
    expect(skippedOf(await runWrite(graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' }))).toEqual([CHANGED]);
    expect(writes(drive.calls)).toEqual([]);
  });

  it('passes over a rename when somebody moved the item to another folder before the write', async () => {
    const drive = createDriveStoreFake();
    const graph = changingAt(drive, NOTES, () => drive.edit('file-notes', { parentId: 'folder-reports' }));
    expect(skippedOf(await runWrite(graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' }))).toEqual([CHANGED]);
    expect(writes(drive.calls)).toEqual([]);
  });

  it('passes over a move of an item that somebody deleted before the write', async () => {
    const drive = createDriveStoreFake();
    const graph = changingAt(drive, NOTES, () => drive.items.delete('file-notes'));
    expect(skippedOf(await runWrite(graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' }))).toEqual([GONE]);
    expect(writes(drive.calls)).toEqual([]);
  });

  it('passes over a move and a copy when another item took the name in the target folder before the write', async () => {
    const taken = (drive: DriveStoreFake, name: string): void => {
      drive.items.set('file-other', { id: 'file-other', name, parentId: 'folder-reports', kind: 'file', cTag: 'c9', content: 'other', versions: [] });
    };
    const moving = createDriveStoreFake();
    const moveGraph = changingAt(moving, '/me/drive/items/folder-reports:/notes.txt', () => taken(moving, 'notes.txt'));
    expect(skippedOf(await runWrite(moveGraph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' }))).toEqual([CHANGED]);
    const copying = createDriveStoreFake();
    const copyGraph = changingAt(copying, '/me/drive/items/folder-reports:/budget.xlsx', () => taken(copying, 'budget.xlsx'));
    expect(skippedOf(await runWrite(copyGraph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }))).toEqual([CHANGED]);
    expect([...writes(moving.calls), ...writes(copying.calls)]).toEqual([]);
  });
});

describe('the refusals of the options of rename, move and copy', () => {
  it('names the option of each bad id, before any call', async () => {
    const drive = createDriveStoreFake();
    const bad = 'x/y';
    expect(await runWrite(drive.graph, 'rename-drive-item', { itemId: bad, name: 'a.txt' })).toStrictEqual(badId('--item-id', bad));
    expect(await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'a.txt', driveId: bad })).toStrictEqual(badId('--drive-id', bad));
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: bad, toFolderId: 'folder-reports' })).toStrictEqual(badId('--item-id', bad));
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: bad })).toStrictEqual(badId('--to-folder-id', bad));
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports', driveId: bad })).toStrictEqual(badId('--drive-id', bad));
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: bad, toFolderId: 'folder-reports' })).toStrictEqual(badId('--item-id', bad));
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: bad })).toStrictEqual(badId('--to-folder-id', bad));
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', toDriveId: bad })).toStrictEqual(badId('--to-drive-id', bad));
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', driveId: bad })).toStrictEqual(badId('--drive-id', bad));
    expect(drive.calls).toEqual([]);
  });

  it('names --name for a bad name, and refuses an empty --drive-id, before any call', async () => {
    const drive = createDriveStoreFake();
    expect(await runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'a?b' })).toStrictEqual(badName('--name', 'a?b'));
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', name: 'a?b' })).toStrictEqual(badName('--name', 'a?b'));
    const empty: ReadonlyArray<[string, Record<string, string>]> = [
      ['rename-drive-item', { itemId: 'file-notes', name: 'a.txt', driveId: '' }],
      ['move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports', driveId: '' }],
      ['copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', driveId: '' }],
    ];
    for (const [name, params] of empty) {
      const answer = await runWrite(drive.graph, name, params);
      expect(answer).toMatchObject({ error: { source: 'validation' } });
      expect((answer['error'] as { code?: unknown }).code).toBeUndefined();
    }
    expect(drive.calls).toEqual([]);
  });

  it('works on the drive of --drive-id', async () => {
    const drive = createDriveStoreFake();
    const targets = await Promise.all([
      runWrite(drive.graph, 'rename-drive-item', { itemId: 'file-notes', name: 'a.txt', driveId: 'b!abc' }, { dryRun: true }),
      runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports', driveId: 'b!abc' }, { dryRun: true }),
      runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports', driveId: 'b!abc' }, { dryRun: true }),
    ]);
    expect(targets.map((answer) => (answer['changes'] as ReadonlyArray<{ target: string }>)[0]?.target)).toEqual([
      '/drives/b!abc/items/file-notes',
      '/drives/b!abc/items/file-notes',
      '/drives/b!abc/items/file-budget/copy',
    ]);
  });

  it('refuses to move or copy under its own name an item whose name OneDrive does not accept', async () => {
    const drive = createDriveStoreFake();
    drive.items.set('file-odd', { id: 'file-odd', name: 'a|b', parentId: 'root-id', kind: 'file', cTag: 'c1', content: 'odd', versions: [] });
    expect(await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-odd', toFolderId: 'folder-reports' })).toStrictEqual(badName('--item-id', 'a|b'));
    expect(await runWrite(drive.graph, 'copy-drive-item', { itemId: 'file-odd', toFolderId: 'folder-reports' })).toStrictEqual(badName('--item-id', 'a|b'));
    expect(writes(drive.calls)).toEqual([]);
  });
});

describe('a copy whose answers miss a field', () => {
  it('says that a monitor with no resourceId has a shape that this CLI cannot read', async () => {
    const drive = createDriveStoreFake();
    const graph: WriteGraph = { ...drive.graph, postAndWait: async () => ok({ status: 'completed' }) };
    expect(await runWrite(graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' })).toStrictEqual({
      error: { message: 'Graph gave a copy monitor in a shape that this CLI cannot read.', source: 'validation' },
    });
  });

  it('records an empty web URL and an empty cTag when the copy has none', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    const graph = answeringAt(drive.graph, '/me/drive/items/copy-1', { id: 'copy-1', name: 'budget.xlsx' });
    const answer = await runWrite(graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' }, { journal });
    expect((answer['changes'] as ReadonlyArray<{ after: unknown }>)[0]?.after).toStrictEqual({ itemId: 'copy-1', name: 'budget.xlsx', webUrl: '' });
    expect((journal.records.get(RUN_ID) as { changes: ReadonlyArray<{ undo: unknown }> }).changes[0]?.undo).toStrictEqual({
      kind: 'delete-copied-drive-item',
      data: { drive: 'me', itemId: 'copy-1', cTag: '' },
    });
  });

  it('sends no driveId when Graph shows no drive on the target folder', async () => {
    const drive = createDriveStoreFake();
    const bodies: unknown[] = [];
    const bare = answeringAt(drive.graph, '/me/drive/items/folder-reports', { id: 'folder-reports', name: 'Reports', folder: { childCount: 0 } });
    const graph: WriteGraph = {
      ...bare,
      postAndWait: async (path, body) => {
        bodies.push(body);
        return drive.graph.postAndWait(path, body);
      },
    };
    await runWrite(graph, 'copy-drive-item', { itemId: 'file-budget', toFolderId: 'folder-reports' });
    expect(bodies).toEqual([{ parentReference: { id: 'folder-reports' }, name: 'budget.xlsx' }]);
  });
});

describe('rename and move when OneDrive fails', () => {
  it('pass on a failed read of the folder of the item', async () => {
    const failing = (): DriveStoreFake => {
      const drive = createDriveStoreFake();
      drive.failures.set('GET /me/drive/items/root-id', BOOM);
      return drive;
    };
    expect(await runWrite(failing().graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' })).toStrictEqual(GRAPH_FAILURE);
    expect(await runWrite(failing().graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' })).toStrictEqual(GRAPH_FAILURE);
  });

  it('says that the answer of the rename has no id that it can read', async () => {
    const drive = createDriveStoreFake();
    const graph: WriteGraph = { ...drive.graph, patch: async () => ok({ name: 'minutes.txt' }) };
    expect(await runWrite(graph, 'rename-drive-item', { itemId: 'file-notes', name: 'minutes.txt' })).toStrictEqual({
      error: { message: 'Graph gave a drive item in a shape that this CLI cannot read.', source: 'validation' },
    });
  });
});

describe('the undo of a move and the docs of the undo', () => {
  it('keeps a moved item where it is when somebody renamed it after the run', async () => {
    const drive = createDriveStoreFake();
    const journal = createRunJournalFake();
    await runWrite(drive.graph, 'move-drive-item', { itemId: 'file-notes', toFolderId: 'folder-reports' }, { journal });
    drive.edit('file-notes', { name: 'notes-final.txt' });
    expect(statusesOf(await undoWrite(drive.graph, journal, true))).toEqual([
      'changed: The item changed after the run, so the undo passes over it. Look at it and reverse it by hand if you still want to.',
    ]);
    expect(drive.items.get('file-notes')?.parentId).toBe('folder-reports');
  });

  it('say what the undo of each command does', () => {
    expect(['rename-drive-item', 'move-drive-item', 'copy-drive-item'].map((name) => commands[name]?.meta.undo)).toEqual([
      'gives the item its old name back, only while it has the new name',
      'moves the item back to its old folder, only while it is in the new folder with its name',
      'moves the copy to the recycle bin, only if its content did not change after the run',
    ]);
  });
});
