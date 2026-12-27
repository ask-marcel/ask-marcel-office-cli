import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoProgress } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { createFromCopy, taskCopySchema } from './todo-copy.ts';
import type { SoughtCopy } from './todo-earlier-undo.ts';
import { earlierCopy, makeKept, NO_PROGRESS } from './todo-earlier-undo.ts';

/*
 * The undo of a delete of a task: the task is made again from the copy in the
 * run journal. When an earlier undo made it already and was killed before the
 * journal had it as undone, this one only answers its id (`earlierCopy`).
 */

/** The undo data of a deleted task. `stamp` is its last change before the delete: a run of version 1.2.0 or older does not have it, and then the start of the run counts. */
export const recreateSchema = z.object({ listId: graphIdSchema, copy: taskCopySchema, stamp: z.string().optional() });

type Recreate = z.infer<typeof recreateSchema>;

const DAY_MS = 86_400_000;

// A copy is not older than the run. One day less, because the clock of this computer can be wrong.
const dayBefore = (ranAt: string | undefined): string | undefined => {
  const time = Date.parse(ranAt ?? '');
  return Number.isNaN(time) ? undefined : new Date(time - DAY_MS).toISOString();
};

const soughtOf = ({ listId, copy, stamp }: Recreate, ranAt: string | undefined): SoughtCopy => ({
  listId,
  title: String(copy.fields['title']),
  since: stamp ?? dayBefore(ranAt),
  work: 'undo of this delete',
  code: 'todo_undo_not_finished',
  found: (copyId, known) =>
    `${known ? 'An earlier undo of this delete did not finish, and' : 'A task with the same title is in the list. An earlier undo of this delete can have been stopped, so'} the task can be there again already (task ${copyId} in list ${listId}). This undo makes no second one. Look at that task in To Do. If it is complete, nothing is left to undo. If it is not complete, delete it and run this undo again. If it is another task, make the deleted task again by hand.`,
});

/** Makes the deleted task again, or names the one that an earlier undo made. The answer gives the new ids. */
export const recreateTask = async (graph: WriteGraph, data: Recreate, progress: UndoProgress = NO_PROGRESS): Promise<Result<unknown, GraphError>> => {
  const earlier = await earlierCopy(graph, soughtOf(data, progress.ranAt), progress);
  if (!earlier.ok) return earlier;
  const made =
    earlier.value === undefined
      ? await makeKept(progress, soughtOf(data, progress.ranAt), async (watch) => createFromCopy(graph, data.listId, data.copy, watch))
      : ok(earlier.value);
  return made.ok ? ok({ now: { listId: data.listId, taskId: made.value.id } }) : made;
};
