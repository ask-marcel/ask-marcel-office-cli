import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoProgress } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { isNotThere } from './mail-folder-reader.ts';
import type { CopyWatch } from './todo-copy.ts';
import { canStillHappen } from './todo-copy.ts';
import type { TodoTask } from './todo-reader.ts';
import { readTask, unreadable } from './todo-reader.ts';
import { badJournal } from './todo-undo-handler.ts';

/*
 * What an undo that makes a task again knows of an earlier undo of the same
 * change, which can have been killed or can still be at work. The undo keeps in
 * the run journal how far it is: before it asks for the copy, when the copy is
 * made, and when the copy has all its items. The next undo looks for that copy
 * first, so it never makes a second one, and it changes no copy that is not
 * complete. Version 3.2.0 kept no progress, so with no word in the journal of
 * its run the undo looks for a copy too.
 */

/** The copy to look for: its list, its title, the time of Graph that it came after (when it is known), and what the undo reverses. */
export type SoughtCopy = {
  readonly listId: GraphId;
  readonly title: string;
  readonly since: string | undefined;
  /** The words for the work that makes the copy, and the code of its refusal. */
  readonly work: 'undo of this move' | 'undo of this delete' | 'move of this task';
  readonly code: 'todo_undo_not_finished' | 'todo_move_not_finished';
  /** The words for a copy of an earlier undo that is not known to be complete; not `known` when it is not sure that there was an earlier undo. */
  readonly found: (copyId: string, known: boolean) => string;
};

const progressSchema = z.object({ copyId: graphIdSchema.optional(), full: z.boolean().optional(), ended: z.boolean().optional() });

type Kept = z.infer<typeof progressSchema> & { readonly recent: boolean };

/** How long an undo that gave no sign can still be at work. */
const AT_WORK_MINUTES = 10;

const GRAPH_ROOT = /^https:\/\/graph\.microsoft\.com\/v1\.0(?=\/me\/todo\/lists\/)/;
const tasksSchema = z.object({
  value: z.array(z.object({ id: z.string(), title: z.string().optional(), createdDateTime: z.string().optional() })),
  '@odata.nextLink': z.string().optional(),
});

/** The refusal of a work that cannot end the work of an earlier one. */
export const stopped = (code: SoughtCopy['code'], message: string): Result<never, GraphError> => err({ type: 'validation_error', code, message });

// A task with no date is not known to be older. The dates are both of Graph, so the clock of this computer does not count.
const isBefore = (made: string | undefined, since: string | undefined): boolean => made !== undefined && since !== undefined && Date.parse(made) < Date.parse(since);

// A task with the title of the copy that came into the list after the change.
const findTwin = async (graph: WriteGraph, sought: SoughtCopy): Promise<Result<string | undefined, GraphError>> => {
  let path: string | undefined = `/me/todo/lists/${sought.listId}/tasks?$top=100`;
  while (path !== undefined) {
    const read = await graph.get(path);
    if (!read.ok) return read;
    const page = tasksSchema.safeParse(read.value);
    if (!page.success) return err(unreadable('the tasks of a To Do list'));
    const twin = page.data.value.find((one) => one.title === sought.title && !isBefore(one.createdDateTime, sought.since));
    if (twin !== undefined) return ok(twin.id);
    const next: string | undefined = page.data['@odata.nextLink'];
    if (next !== undefined && !GRAPH_ROOT.test(next)) return err(unreadable('the next page of a To Do list'));
    path = next?.replace(GRAPH_ROOT, '');
  }
  return ok(undefined);
};

const wait = ({ work, code }: SoughtCopy): Result<never, GraphError> =>
  stopped(
    code,
    `An earlier ${work} started less than ${AT_WORK_MINUTES} minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait ${AT_WORK_MINUTES} minutes, then run ${work.startsWith('undo') ? 'this undo' : 'this command'} again.`
  );

const afterCopy = async (graph: WriteGraph, sought: SoughtCopy, copyId: GraphId, kept: Kept): Promise<Result<TodoTask | undefined, GraphError>> => {
  const copy = await readTask(graph, sought.listId, copyId);
  if (!copy.ok) return isNotThere(copy.error) ? ok(undefined) : copy;
  if (kept.full === true) return copy;
  return kept.recent ? wait(sought) : stopped(sought.code, sought.found(copyId, true));
};

// `recent`: Microsoft can still be at work on a request of the earlier undo.
const isRecent = (kept: z.infer<typeof progressSchema> & { readonly at: string }, now: Date): boolean =>
  kept.ended !== true && Math.abs(now.getTime() - Date.parse(kept.at)) < AT_WORK_MINUTES * 60_000;

const keptOf = (progress: UndoProgress): Result<Kept | undefined, GraphError> => {
  const now = progress.now();
  if (progress.kept === undefined) return ok(undefined);
  const kept = progressSchema.safeParse(progress.kept.data);
  return kept.success ? ok({ ...kept.data, recent: isRecent({ ...kept.data, at: progress.kept.at }, now) }) : err(badJournal);
};

/** The progress for a caller of an undo handler that keeps none. */
export const NO_PROGRESS: UndoProgress = { complete: false, keep: async () => ok(undefined), now: () => new Date() };

/** The complete copy that an earlier undo made; undefined when there is none, so that this undo makes it; an error when that is not sure. */
export const earlierCopy = async (graph: WriteGraph, sought: SoughtCopy, progress: UndoProgress): Promise<Result<TodoTask | undefined, GraphError>> => {
  const kept = keptOf(progress);
  if (!kept.ok) return kept;
  if (kept.value?.copyId !== undefined) return afterCopy(graph, sought, kept.value.copyId, kept.value);
  if (kept.value?.recent === true) return wait(sought);
  if (kept.value === undefined && progress.complete) return ok(undefined);
  // It is not known if an earlier undo made the copy.
  const twin = await findTwin(graph, sought);
  if (!twin.ok) return twin;
  return twin.value === undefined ? ok(undefined) : stopped(sought.code, sought.found(twin.value, kept.value !== undefined));
};

/** Makes the copy with `make`, and keeps in the run journal how far it is. */
export const makeKept = async (
  progress: UndoProgress,
  { work, code }: Pick<SoughtCopy, 'work' | 'code'>,
  make: (watch: CopyWatch) => Promise<Result<TodoTask, GraphError>>
): Promise<Result<TodoTask, GraphError>> => {
  const asked = await progress.keep({});
  if (!asked.ok) return stopped(code, `The run journal could not be written, so ${work.startsWith('undo') ? 'this undo' : 'this command'} did not start: ${asked.error.message}`);
  let made = false;
  const copy = await make(async (copyId, full) => {
    made = true;
    return progress.keep({ copyId, full });
  });
  if (!copy.ok && !made && !canStillHappen(copy.error)) await progress.keep({ ended: true });
  return copy;
};
