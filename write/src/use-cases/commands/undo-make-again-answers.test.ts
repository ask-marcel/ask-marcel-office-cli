import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { RunRecord } from '@ask-marcel/office-core/use-cases/commands/record-run.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { World } from '../../test-helpers/made-again-worlds.ts';
import { WORLDS } from '../../test-helpers/made-again-worlds.ts';
import { RUN_ID } from '../../test-helpers/run-write.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * What the undo of a deleted thing makes of the answers of Graph: the id of
 * the thing, an answer with no id, another thing in the list, and a list that
 * it cannot read.
 */

const START = Date.parse('2026-11-18T09:10:00.000Z');

const undo = async (graph: WriteGraph, journal: RunJournalFake, minutes = 0): Promise<UndoReport['changes'][number] | undefined> => {
  const report = await undoRun({ journal, graph, handlers: undoHandlers, now: () => new Date(START + minutes * 60_000) }, RUN_ID, true);
  return report.ok ? report.value.changes[0] : undefined;
};

const recordOf = (world: World): RunRecord => world.journal.records.get(RUN_ID) as RunRecord;

const LISTS: Readonly<Record<string, string>> = {
  'step in task task-a in list list-a': 'steps of a To Do task',
  'file in task task-a in list list-a': 'attachments of a To Do task',
  'file in a mail draft (d1)': 'attachments of a mail draft',
  'file in a calendar draft (ev-a)': 'attachments of a calendar draft',
  'calendar draft in your calendar': 'calendar drafts of your calendar',
  'bucket in plan plan-1': 'buckets of a Planner plan',
  'task in plan plan-1': 'tasks of a Planner plan',
};

for (const [kind, deleted] of Object.entries(WORLDS)) {
  describe(`the answers for the undo of a deleted ${kind}`, () => {
    it('are not needed twice: the run says that its undo keeps the progress, and the next undo gives the id that the first one kept', async () => {
      const world = await deleted();
      expect(recordOf(world)).toMatchObject({ version: 2, changes: [{ undo: { keepsProgress: true } }] });
      const fresh = recordOf(world).changes.map(({ undo: step }) => step);
      await undo(world.graph, world.journal);
      const [id = ''] = world.there();
      const record = recordOf(world);
      const changes = record.changes.map(({ undoneAt: _undoneAt, ...change }, index) => ({ ...change, undo: fresh[index] ?? change.undo }));
      world.journal.records.set(RUN_ID, { ...record, changes });
      const next = await undo(world.graph, world.journal);
      expect(next?.status).toBe('undone');
      expect(Object.values(next?.now as object)).toContain(id);
      expect(world.there()).toEqual([id]);
    });

    it('do not take a thing of another name for its copy', async () => {
      const world = await deleted();
      recordOf(world).changes.forEach((change) => delete (change.undo as { keepsProgress?: boolean }).keepsProgress);
      const other = { id: 'other', displayName: 'Other', name: 'Other', subject: 'Other', title: 'Other' };
      world.more.push(other);
      const graph: WriteGraph = {
        ...world.graph,
        // The buckets have an order hint, which the undo reads too.
        get: async (path, headers) => (kind.startsWith('bucket') && path === world.list ? ok({ value: [{ ...other, orderHint: 'a' }] }) : world.graph.get(path, headers)),
      };
      expect((await undo(graph, world.journal))?.status).toBe('undone');
      expect(world.there()).toHaveLength(1);
    });

    it('name the list that cannot be read', async () => {
      const world = await deleted();
      recordOf(world).changes.forEach((change) => delete (change.undo as { keepsProgress?: boolean }).keepsProgress);
      const graph: WriteGraph = { ...world.graph, get: async (path, headers) => (path === world.list ? ok({ bogus: true }) : world.graph.get(path, headers)) };
      expect((await undo(graph, world.journal))?.reason).toBe(`Graph gave the ${LISTS[kind]} in a shape that this CLI cannot read.`);
    });

    it('with no id, or with one that is not an id of Graph, give none and keep none', async () => {
      for (const id of [undefined, 7, '../x', 'no object']) {
        const world = await deleted();
        const answer = ok(id === 'no object' ? id : { id });
        const graph: WriteGraph = {
          ...world.graph,
          post: async () => answer,
          uploadAttachment: async () => ok({ name: 'x', size: 1, id: id === 'no object' ? undefined : (id as string) }),
        };
        const undone = await undo(graph, world.journal);
        const needsId = kind.startsWith('calendar') || kind.startsWith('task');
        expect(undone?.status).toBe(needsId ? 'failed' : 'undone');
        expect(undone?.now).toBeUndefined();
        expect(JSON.stringify(recordOf(world))).not.toContain('"full"');
      }
    });
  });
}

describe('the undo of a removed file', () => {
  it('sends the content type only when the run kept one', async () => {
    for (const [kind, keys] of [
      ['file in task task-a in list list-a', ['name', 'bytes']],
      ['file in a mail draft (d1)', ['name', 'bytes', 'contentType']],
    ] as const) {
      const world = await WORLDS[kind]?.();
      const sent: string[][] = [];
      if (world === undefined) throw new Error('no world');
      const uploadAttachment: WriteGraph['uploadAttachment'] = async (target, file) => {
        sent.push(Object.keys(file));
        return world.graph.uploadAttachment(target, file);
      };
      await undo({ ...world.graph, uploadAttachment }, world.journal);
      expect(sent).toEqual([[...keys]]);
    }
  });
});

describe('the undo of a deleted Planner bucket', () => {
  it('names the buckets that it cannot read when it looks for its copy, after a good read for the place', async () => {
    const world = await WORLDS['bucket in plan plan-1']?.();
    if (world === undefined) throw new Error('no world');
    recordOf(world).changes.forEach((change) => delete (change.undo as { keepsProgress?: boolean }).keepsProgress);
    let reads = 0;
    const graph: WriteGraph = { ...world.graph, get: async (path, headers) => (path === world.list && ++reads === 2 ? ok({ bogus: true }) : world.graph.get(path, headers)) };
    expect((await undo(graph, world.journal))?.reason).toBe('Graph gave the buckets of a Planner plan in a shape that this CLI cannot read.');
    expect([reads, world.there()]).toEqual([2, []]);
  });
});
