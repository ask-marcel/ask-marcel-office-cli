import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoProgress } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { createFromCopy, deleteOriginal, readCopy } from './todo-copy.ts';
import type { SoughtCopy } from './todo-earlier-undo.ts';
import { earlierCopy, makeKept, NO_PROGRESS, stopped } from './todo-earlier-undo.ts';
import type { TodoTask } from './todo-reader.ts';
import { readTask } from './todo-reader.ts';

/*
 * The undo of a move of a task: a copy in the list of before, then the delete
 * of the moved task. When an earlier undo was killed between the two, this one
 * deletes the moved task only (`earlierCopy`). It never deletes a copy.
 */

type MoveBack = { readonly listId: GraphId; readonly taskId: GraphId; readonly stamp: string; readonly backTo: GraphId };

const BY_HAND =
  'Look at the two tasks in To Do. If the copy is not complete, delete it and run this undo again. If it is complete, delete the moved task: then nothing is left to undo. If it is another task, move the task by hand.';

const soughtOf = (task: TodoTask, data: MoveBack): SoughtCopy => ({
  listId: data.backTo,
  title: task.title,
  since: data.stamp,
  work: 'undo of this move',
  code: 'todo_undo_not_finished',
  found: (copyId, known) => {
    const what = known
      ? `An earlier undo of this move did not finish, and its copy can be there already (task ${copyId} in list ${data.backTo}). This undo makes no second copy.`
      : `A task with the same title came into the list after the move (task ${copyId} in list ${data.backTo}). It can be the copy of an earlier undo that was stopped, so this undo changes nothing.`;
    return `${what} The moved task is task ${task.id} in list ${task.listId}. ${BY_HAND}`;
  },
});

const copyBack = async (graph: WriteGraph, task: TodoTask, backTo: GraphId, progress: UndoProgress): Promise<Result<TodoTask, GraphError>> => {
  const copy = await readCopy(graph, task);
  return copy.ok ? makeKept(progress, { work: 'undo of this move', code: 'todo_undo_not_finished' }, async (watch) => createFromCopy(graph, backTo, copy.value, watch)) : copy;
};

// The copy stays when the delete fails: the journal says that it is full, so the next undo does the delete only.
const endMove = async (graph: WriteGraph, task: TodoTask, copy: TodoTask): Promise<Result<TodoTask, GraphError>> => {
  const deleted = await deleteOriginal(graph, task);
  if (deleted.state === 'gone') return ok(copy);
  return stopped(
    'todo_undo_not_finished',
    `The task is back in its list (task ${copy.id} in list ${copy.listId}), but the delete of the moved task (task ${task.id} in list ${task.listId}) failed: ${deleted.error.message} Both stay for now. Run this undo again in some minutes: it deletes the moved task if it is still there.`
  );
};

/** Moves the task back to the list `backTo`, or ends the work of an earlier undo. The answer gives the new ids. */
export const moveTaskBack = async (graph: WriteGraph, data: MoveBack, progress: UndoProgress = NO_PROGRESS): Promise<Result<unknown, GraphError>> => {
  const task = await readTask(graph, data.listId, data.taskId);
  if (!task.ok) return task;
  const earlier = await earlierCopy(graph, soughtOf(task.value, data), progress);
  if (!earlier.ok) return earlier;
  const copy = earlier.value === undefined ? await copyBack(graph, task.value, data.backTo, progress) : ok(earlier.value);
  if (!copy.ok) return copy;
  const moved = await endMove(graph, task.value, copy.value);
  return moved.ok ? ok({ now: { listId: data.backTo, taskId: moved.value.id } }) : moved;
};
