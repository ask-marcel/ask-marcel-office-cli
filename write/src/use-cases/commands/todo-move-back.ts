import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoProgress } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { isNotThere } from './mail-folder-reader.ts';
import { canStillHappen, createFromCopy, deleteOriginal, readCopy } from './todo-copy.ts';
import type { TodoTask } from './todo-reader.ts';
import { readTask, unreadable } from './todo-reader.ts';
import { badJournal } from './todo-undo-handler.ts';

/*
 * The undo of a move of a task: a copy in the list of before, then the delete
 * of the moved task. An undo can be killed between the two, so it keeps in the
 * run journal how far it is: before the copy, when the copy is made, and when
 * the copy has all its items. The next undo then ends that work, or says what
 * it found: it never makes a second copy, and it deletes no copy. Version 3.2.0
 * kept no progress, so with no word in the journal it looks for a copy first.
 */

type MoveBack = { readonly listId: GraphId; readonly taskId: GraphId; readonly stamp: string; readonly backTo: GraphId };

const progressSchema = z.object({ copyId: graphIdSchema.optional(), full: z.boolean().optional(), ended: z.boolean().optional() });

type Kept = z.infer<typeof progressSchema> & { readonly recent: boolean };

/** How long an undo that gave no sign can still be at work. */
const AT_WORK_MINUTES = 10;

const GRAPH_ROOT = /^https:\/\/graph\.microsoft\.com\/v1\.0(?=\/me\/todo\/lists\/)/;
const tasksSchema = z.object({
  value: z.array(z.object({ id: z.string(), title: z.string().optional(), createdDateTime: z.string().optional() })),
  '@odata.nextLink': z.string().optional(),
});

const stopped = (message: string): Result<never, GraphError> => err({ type: 'validation_error', code: 'todo_undo_not_finished', message });

const BY_HAND =
  'Look at the two tasks in To Do. If the copy is not complete, delete it and run this undo again. If it is complete, delete the moved task: then nothing is left to undo. If it is another task, move the task by hand.';

const wait = (): Result<never, GraphError> =>
  stopped(
    `An earlier undo of this move started less than ${AT_WORK_MINUTES} minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait ${AT_WORK_MINUTES} minutes, then run this undo again.`
  );

const copyFound = (task: TodoTask, backTo: GraphId, copyId: string): Result<never, GraphError> =>
  stopped(
    `An earlier undo of this move did not finish, and its copy can be there already (task ${copyId} in list ${backTo}). This undo makes no second copy. The moved task is task ${task.id} in list ${task.listId}. ${BY_HAND}`
  );

const sameTitle = (task: TodoTask, backTo: GraphId, twinId: string): Result<never, GraphError> =>
  stopped(
    `A task with the same title came into the list after the move (task ${twinId} in list ${backTo}). It can be the copy of an earlier undo that was stopped, so this undo changes nothing. The moved task is task ${task.id} in list ${task.listId}. ${BY_HAND}`
  );

// A task with no date is not known to be older.
const isBefore = (made: string | undefined, move: string): boolean => made !== undefined && Date.parse(made) < Date.parse(move);

// A task with the title of the moved task that came into the list after the move. The dates are both of Graph, so the clock of this computer does not count.
const findTwin = async (graph: WriteGraph, task: TodoTask, data: MoveBack): Promise<Result<string | undefined, GraphError>> => {
  let path: string | undefined = `/me/todo/lists/${data.backTo}/tasks?$top=100`;
  while (path !== undefined) {
    const read = await graph.get(path);
    if (!read.ok) return read;
    const page = tasksSchema.safeParse(read.value);
    if (!page.success) return err(unreadable('the tasks of a To Do list'));
    const twin = page.data.value.find((one) => one.title === task.title && !isBefore(one.createdDateTime, data.stamp));
    if (twin !== undefined) return ok(twin.id);
    const next: string | undefined = page.data['@odata.nextLink'];
    if (next !== undefined && !GRAPH_ROOT.test(next)) return err(unreadable('the next page of a To Do list'));
    path = next?.replace(GRAPH_ROOT, '');
  }
  return ok(undefined);
};

// The complete copy of an earlier undo, which needs only the delete of the moved task; undefined when there is no copy yet.
type Next = TodoTask | undefined;

const afterCopy = async (
  graph: WriteGraph,
  task: TodoTask,
  data: MoveBack,
  copyId: GraphId,
  state: { readonly full: boolean; readonly recent: boolean }
): Promise<Result<Next, GraphError>> => {
  const copy = await readTask(graph, data.backTo, copyId);
  if (!copy.ok) return isNotThere(copy.error) ? ok(undefined) : copy;
  if (state.full) return copy;
  return state.recent ? wait() : copyFound(task, data.backTo, copyId);
};

// `recent`: Microsoft can still be at work on a request of the earlier undo.
const isRecent = (kept: z.infer<typeof progressSchema> & { readonly at: string }, now: Date): boolean =>
  kept.ended !== true && Math.abs(now.getTime() - Date.parse(kept.at)) < AT_WORK_MINUTES * 60_000;

const nextStep = async (graph: WriteGraph, task: TodoTask, data: MoveBack, kept: Kept | undefined, complete: boolean): Promise<Result<Next, GraphError>> => {
  if (kept?.copyId !== undefined) return afterCopy(graph, task, data, kept.copyId, { full: kept.full === true, recent: kept.recent });
  if (kept?.recent === true) return wait();
  if (kept === undefined && complete) return ok(undefined);
  // It is not known if an earlier undo made the copy.
  const twin = await findTwin(graph, task, data);
  if (!twin.ok) return twin;
  if (twin.value === undefined) return ok(undefined);
  return kept === undefined ? sameTitle(task, data.backTo, twin.value) : copyFound(task, data.backTo, twin.value);
};

const copyBack = async (graph: WriteGraph, task: TodoTask, backTo: GraphId, progress: UndoProgress): Promise<Result<TodoTask, GraphError>> => {
  const copy = await readCopy(graph, task);
  if (!copy.ok) return copy;
  const asked = await progress.keep({});
  if (!asked.ok) return stopped(`The run journal could not be written, so this undo did not start: ${asked.error.message}`);
  let made = false;
  const created = await createFromCopy(graph, backTo, copy.value, async (copyId, full) => {
    made = true;
    return progress.keep({ copyId, full });
  });
  if (!created.ok && !made && !canStillHappen(created.error)) await progress.keep({ ended: true });
  return created;
};

// The copy stays when the delete fails: the journal says that it is full, so the next undo does the delete only.
const endMove = async (graph: WriteGraph, task: TodoTask, copy: TodoTask): Promise<Result<TodoTask, GraphError>> => {
  const deleted = await deleteOriginal(graph, task);
  if (deleted.state === 'gone') return ok(copy);
  return stopped(
    `The task is back in its list (task ${copy.id} in list ${copy.listId}), but the delete of the moved task (task ${task.id} in list ${task.listId}) failed: ${deleted.error.message} Both stay for now. Run this undo again in some minutes: it deletes the moved task if it is still there.`
  );
};

const NO_PROGRESS: UndoProgress = { complete: false, keep: async () => ok(undefined), now: () => new Date() };

const keptOf = (progress: UndoProgress): Result<Kept | undefined, GraphError> => {
  const now = progress.now();
  if (progress.kept === undefined) return ok(undefined);
  const kept = progressSchema.safeParse(progress.kept.data);
  return kept.success ? ok({ ...kept.data, recent: isRecent({ ...kept.data, at: progress.kept.at }, now) }) : err(badJournal);
};

/** Moves the task back to the list `backTo`, or ends the work of an earlier undo. The answer gives the new ids. */
export const moveTaskBack = async (graph: WriteGraph, data: MoveBack, progress: UndoProgress = NO_PROGRESS): Promise<Result<unknown, GraphError>> => {
  const task = await readTask(graph, data.listId, data.taskId);
  if (!task.ok) return task;
  const kept = keptOf(progress);
  if (!kept.ok) return kept;
  const next = await nextStep(graph, task.value, data, kept.value, progress.complete);
  if (!next.ok) return next;
  const copy = next.value === undefined ? await copyBack(graph, task.value, data.backTo, progress) : ok(next.value);
  if (!copy.ok) return copy;
  const moved = await endMove(graph, task.value, copy.value);
  return moved.ok ? ok({ now: { listId: data.backTo, taskId: moved.value.id } }) : moved;
};
