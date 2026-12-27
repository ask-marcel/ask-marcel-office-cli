import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { runWrite } from '../../test-helpers/run-write.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';

/*
 * An error on the delete of the original does not prove that the original is
 * still there. A move that then deleted its copy would lose the task.
 */

const LOST: GraphError = { type: 'network_error', message: 'The answer was lost.' };

describe('the delete of the original of a moved task, when its answer is an error', () => {
  const move = async (graph: WriteGraph): Promise<Record<string, unknown>> => runWrite(graph, 'move-todo-task', { list: 'Tasks', taskId: 'task-a', to: 'Later' });

  it('keeps the copy when the original is gone: the answer was lost, or another undo deleted it', async () => {
    const todo = createSeededTodoStore();
    const answerLost: WriteGraph = {
      ...todo.graph,
      delete: async (path) => {
        await todo.graph.delete(path);
        return err(LOST);
      },
    };
    expect(await move(answerLost)).toMatchObject({ done: 1 });
    expect([...todo.tasks.values()].map((task) => task['listId'])).toEqual(['list-b']);
  });

  it('keeps both tasks when no answer came and the original is still there, because Microsoft can delete it a moment later', async () => {
    const late = [LOST, ...[408, 501, 504].map((status): GraphError => ({ type: 'api_error', status, message: 'x' }))];
    for (const error of late) {
      const todo = createSeededTodoStore();
      const run = await move({ ...todo.graph, delete: async () => err(error) });
      expect((run['error'] as { message: string }).message).toContain('so the CLI keeps the copy');
      expect(todo.tasks.size).toBe(2);
    }
  });

  it('keeps both tasks, and says so, when it cannot read if the original is there', async () => {
    const todo = createSeededTodoStore();
    let deleted = false;
    const graph: WriteGraph = {
      ...todo.graph,
      delete: async () => {
        deleted = true;
        return err(LOST);
      },
      get: async (path, headers) => (deleted ? err(LOST) : todo.graph.get(path, headers)),
    };
    const run = await move(graph);
    const copy = [...todo.tasks.keys()].find((id) => id !== 'task-a');
    expect(run['error']).toEqual({
      source: 'validation',
      code: 'todo_move_failed',
      message: `The copy of the task is made, but the delete of the original failed: The answer was lost. Microsoft can still delete the original (task task-a in list list-a), so the CLI keeps the copy (task ${copy} in list list-b). Look in both lists in some minutes. If the task is in both, delete one in To Do.`,
    });
    expect([...todo.tasks.keys()]).toEqual(['task-a', copy ?? '']);
  });
});
