import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { undoHandlers } from './write-commands.ts';

/* What the undo of a moved task keeps for the next undo when a request of it failed. */

const FAILED = { type: 'api_error', status: 403, message: 'Access is denied.' } as const;
const DATA = { listId: 'list-a', taskId: 'task-a', stamp: '2026-11-17T08:00:00Z', backTo: 'list-b' };
const NOW = new Date('2026-11-18T09:10:00.000Z');

const undoKeeping = async (
  todo: ReturnType<typeof createSeededTodoStore>,
  before?: Record<string, unknown>
): Promise<{ readonly answer: unknown; readonly kept: ReadonlyArray<unknown> }> => {
  const kept: unknown[] = [];
  const answer = await undoHandlers['move-todo-task-back']?.apply(todo.graph, DATA, {
    ...(before === undefined ? {} : { kept: { at: NOW.toISOString(), data: before } }),
    keep: async (data) => {
      kept.push(data);
      return ok(undefined);
    },
    now: () => NOW,
    complete: true,
  });
  return { answer, kept };
};

describe('the undo of a moved task', () => {
  it('keeps that it asked for the copy, that the copy is made, and that it is complete', async () => {
    expect((await undoKeeping(createSeededTodoStore())).kept).toEqual([{}, { copyId: 'task-1', full: false }, { copyId: 'task-1', full: true }]);
  });

  it('keeps the id of a part copy that it could not delete', async () => {
    const todo = createSeededTodoStore();
    todo.failures.set('POST /me/todo/lists/list-b/tasks/task-1/checklistItems', FAILED);
    todo.failures.set('DELETE /me/todo/lists/list-b/tasks/task-1', FAILED);
    expect((await undoKeeping(todo)).kept).toEqual([{}, { copyId: 'task-1', full: false }]);
  });

  it('keeps that it is at its end when Microsoft refused the copy', async () => {
    const todo = createSeededTodoStore();
    todo.failures.set('POST /me/todo/lists/list-b/tasks', FAILED);
    expect(await undoKeeping(todo)).toEqual({ answer: err(FAILED), kept: [{}, { ended: true }] });
  });

  it('has an error code of its own when an earlier undo did not finish', async () => {
    const todo = createSeededTodoStore();
    await todo.graph.post('/me/todo/lists/list-b/tasks', { title: 'Send the report' });
    const { answer, kept } = await undoKeeping(todo, { copyId: 'task-1', full: false });
    expect(answer).toMatchObject({ ok: false, error: { type: 'validation_error', code: 'todo_undo_not_finished' } });
    expect(kept).toEqual([]);
  });
});
