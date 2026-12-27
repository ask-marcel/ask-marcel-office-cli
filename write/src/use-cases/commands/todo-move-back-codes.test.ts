import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoProgress } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { undoHandlers } from './write-commands.ts';

/* The code of an undo of a move that could not end, for a program that calls the handler itself. */

const back = async (graph: WriteGraph, keep: UndoProgress['keep']): Promise<unknown> =>
  undoHandlers['move-todo-task-back']?.apply(
    graph,
    { listId: 'list-a', taskId: 'task-a', stamp: '2026-11-18T09:00:00Z', backTo: 'list-b' },
    { complete: true, keep, now: () => new Date('2026-11-19T10:00:00Z') }
  );

describe('the undo of a moved task that cannot end', () => {
  it('has one code: when the journal cannot be written, and when the moved task cannot be deleted', async () => {
    const refusal = { ok: false, error: { type: 'validation_error', code: 'todo_undo_not_finished' } };
    const { graph } = createSeededTodoStore();
    expect(await back(graph, async () => err({ type: 'io_failed', message: 'the disk is full' }))).toMatchObject(refusal);
    expect(await back({ ...graph, delete: async () => err({ type: 'network_error', message: 'x' }) }, async () => ok(undefined))).toMatchObject(refusal);
  });
});
