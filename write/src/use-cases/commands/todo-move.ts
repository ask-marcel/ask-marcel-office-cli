import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WorkNotes, WorkProgress } from '@ask-marcel/office-core/use-cases/commands/work-notes.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { createFromCopy, deleteOriginal, readCopy } from './todo-copy.ts';
import type { SoughtCopy } from './todo-earlier-undo.ts';
import { earlierCopy, makeKept, NO_PROGRESS } from './todo-earlier-undo.ts';
import type { TodoTask } from './todo-reader.ts';
import { taskPath } from './todo-reader.ts';

/*
 * The move of a task to another list: a full copy there, then the delete of
 * the original. A move that was killed between the two left the task in both
 * lists, and the same command made one more copy. So the move keeps a note of
 * how far it is, and the next one of the same task ends that work.
 */

const NO_NOTE: WorkProgress = { ...NO_PROGRESS, complete: true, end: async () => undefined };

// `stamp` and `title` are those of the task when its copy was made.
const noteSchema = z.object({ toListId: graphIdSchema, stamp: z.string(), title: z.string() });

const soughtOf = (task: TodoTask, listId: GraphId, copied: Pick<TodoTask, 'title' | 'stamp'>): SoughtCopy => ({
  listId,
  title: copied.title,
  since: copied.stamp,
  work: 'move of this task',
  code: 'todo_move_not_finished',
  found: (copyId) =>
    `An earlier move of this task did not finish, and its copy can be there already (task ${copyId} in list ${listId}). This command changed nothing. The task is still there as task ${task.id} in list ${task.listId}. Look at the two tasks in To Do. If the copy is not complete, delete it and run this command again. If it is complete, delete the other one: then the task is moved. If it is another task, move the task by hand.`,
});

// The copy that an earlier move of the task made. The task can be changed since: the copy has the title of before, and is older than the change. A copy for another list, or from before a change of the task, does not end this move.
const earlierMove = async (graph: WriteGraph, task: TodoTask, toListId: GraphId, progress: WorkProgress): Promise<Result<TodoTask | undefined, GraphError>> => {
  const note = noteSchema.safeParse(progress.kept?.data);
  const listId = note.success ? note.data.toListId : toListId;
  const isSame = note.success && listId === toListId && note.data.stamp === task.stamp;
  const { kept } = progress;
  return earlierCopy(
    graph,
    soughtOf(task, listId, note.success ? note.data : task),
    kept === undefined || isSame ? progress : { ...progress, kept: { ...kept, data: { ...kept.data, full: false } } }
  );
};

const newCopy = async (graph: WriteGraph, task: TodoTask, toListId: GraphId, progress: WorkProgress): Promise<Result<TodoTask, GraphError>> => {
  const copy = await readCopy(graph, task);
  if (!copy.ok) return copy;
  const keep: WorkProgress['keep'] = async (data) => progress.keep({ ...data, toListId, stamp: task.stamp, title: task.title });
  return makeKept({ ...progress, keep }, soughtOf(task, toListId, task), async (watch) => createFromCopy(graph, toListId, copy.value, watch));
};

// What the answer says of the copy when the original is there, or can be there.
const copyAfter = async (graph: WriteGraph, task: TodoTask, copy: TodoTask, state: 'there' | 'unknown', progress: WorkProgress): Promise<string> => {
  const where = `(task ${copy.id} in list ${copy.listId})`;
  if (state === 'unknown')
    return `Microsoft can still delete the original (task ${task.id} in list ${task.listId}), so the CLI keeps the copy ${where}. Look in both lists in some minutes. If the task is in both, delete one in To Do.`;
  const removed = await graph.delete(taskPath(copy.listId, copy.id));
  if (!removed.ok) return `The CLI could not delete the copy ${where}: the task is now in both lists. Delete one in To Do.`;
  await progress.end();
  return 'The CLI deleted the copy again, so the task stays in its list.';
};

const moveNow = async (graph: WriteGraph, task: TodoTask, toListId: GraphId, progress: WorkProgress): Promise<Result<TodoTask, GraphError>> => {
  const earlier = await earlierMove(graph, task, toListId, progress);
  if (!earlier.ok) return earlier;
  const copy = earlier.value === undefined ? await newCopy(graph, task, toListId, progress) : ok(earlier.value);
  if (!copy.ok) return copy;
  const deleted = await deleteOriginal(graph, task);
  if (deleted.state === 'gone') {
    await progress.end();
    return copy;
  }
  return err({
    type: 'validation_error',
    code: 'todo_move_failed',
    message: `The copy of the task is made, but the delete of the original failed: ${deleted.error.message} ${await copyAfter(graph, task, copy.value, deleted.state, progress)}`,
  });
};

/**
 * Moves the task to the list `toListId`, or ends the work of an earlier move of
 * it. If the copy fails, or Microsoft refuses the delete of the original, the
 * copy is deleted again and the original stays: the answer is the error.
 */
export const moveTask = async (graph: WriteGraph, task: TodoTask, toListId: GraphId, notes?: WorkNotes): Promise<Result<TodoTask, GraphError>> =>
  notes === undefined ? moveNow(graph, task, toListId, NO_NOTE) : notes(`move-todo-task ${task.id}`, async (progress) => moveNow(graph, task, toListId, progress));
