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
import { isUnanswered } from './todo-copy.ts';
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
 * its run the undo looks for a copy too. `undo-make-again.ts` uses the same
 * rules (`earlierWork`, `makeKept`) for each other thing that an undo makes.
 */

/** The words of a work that makes a thing, and how to look for what an earlier one made. */
export type WorkWords = {
  /** The words for the work that makes the copy, and the code of its refusal. */
  readonly work: 'undo of this move' | 'undo of this delete' | 'move of this task' | 'undo of this change';
  readonly code: 'todo_undo_not_finished' | 'todo_move_not_finished' | 'undo_not_finished';
  /** The words for a copy of an earlier undo that is not known to be complete; not `known` when it is not sure that there was an earlier undo. */
  readonly found: (copyId: string, known: boolean) => string;
};

/** Reads the thing with an id, and looks for one that can be the work of an earlier undo. */
export type EarlierLook<T> = WorkWords & {
  readonly read: (id: GraphId) => Promise<Result<T, GraphError>>;
  readonly twin: () => Promise<Result<string | undefined, GraphError>>;
};

/** The copy to look for: its list, its title, the time of Graph that it came after (when it is known), and what the undo reverses. */
export type SoughtCopy = {
  readonly listId: GraphId;
  readonly title: string;
  readonly since: string | undefined;
} & WorkWords;

const progressSchema = z.object({ copyId: graphIdSchema.optional(), full: z.boolean().optional(), ended: z.boolean().optional() });

type Kept = z.infer<typeof progressSchema> & { readonly recent: boolean };

/** How long an undo that gave no sign can still be at work. */
const AT_WORK_MINUTES = 10;

const GRAPH = 'https://graph.microsoft.com/v1.0';
const pageSchema = z.object({
  value: z.array(z.object({ id: z.string(), createdDateTime: z.string().optional(), lastModifiedDateTime: z.string().optional() }).loose()),
  '@odata.nextLink': z.string().optional(),
});

/** The refusal of a work that cannot end the work of an earlier one. */
export const stopped = (code: SoughtCopy['code'], message: string): Result<never, GraphError> => err({ type: 'validation_error', code, message });

// A task with no date is not known to be older. The dates are both of Graph, so the clock of this computer does not count.
const isBefore = (made: string | undefined, since: string | undefined): boolean => made !== undefined && since !== undefined && Date.parse(made) < Date.parse(since);

/** A list of Graph to look in: its path, its words in an error (`items` of `of`), and what makes one of its things the same. Things that are older than `since` do not count. */
export type Listed = {
  readonly path: string;
  readonly items: string;
  readonly of: string;
  readonly since: string | undefined;
  readonly same: (item: Readonly<Record<string, unknown>>) => boolean;
};

/** The id of the first thing of the list that is the same; undefined when there is none. */
export const findListed = async (graph: WriteGraph, { path: first, items, of, since, same }: Listed): Promise<Result<string | undefined, GraphError>> => {
  const root = `${GRAPH}${first.split('/').slice(0, 4).join('/').split('?')[0]}`;
  let path: string | undefined = first;
  while (path !== undefined) {
    const read = await graph.get(path);
    if (!read.ok) return read;
    const page = pageSchema.safeParse(read.value);
    if (!page.success) return err(unreadable(`the ${items} of ${of}`));
    const twin = page.data.value.find((one) => same(one) && !isBefore(one.createdDateTime ?? one.lastModifiedDateTime, since));
    if (twin !== undefined) return ok(twin.id);
    const next: string | undefined = page.data['@odata.nextLink'];
    if (next !== undefined && !next.startsWith(root)) return err(unreadable(`the next page of ${of}`));
    path = next?.slice(GRAPH.length);
  }
  return ok(undefined);
};

const DAY_MS = 86_400_000;

/** What an undo makes is not older than the run. One day less, because the clock of this computer can be wrong. */
export const sinceRun = ({ ranAt }: UndoProgress): string | undefined => {
  const time = Date.parse(ranAt ?? '');
  return Number.isNaN(time) ? undefined : new Date(time - DAY_MS).toISOString();
};

const wait = ({ work, code }: WorkWords): Result<never, GraphError> =>
  stopped(
    code,
    `An earlier ${work} started less than ${AT_WORK_MINUTES} minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait ${AT_WORK_MINUTES} minutes, then run ${work.startsWith('undo') ? 'this undo' : 'this command'} again.`
  );

const afterCopy = async <T>(look: EarlierLook<T>, copyId: GraphId, kept: Kept): Promise<Result<T | undefined, GraphError>> => {
  const copy = await look.read(copyId);
  if (!copy.ok) return isNotThere(copy.error) ? ok(undefined) : copy;
  if (kept.full === true) return copy;
  return kept.recent ? wait(look) : stopped(look.code, look.found(copyId, true));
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

/** The complete thing that an earlier undo made; undefined when there is none, so that this undo makes it; an error when that is not sure. */
export const earlierWork = async <T>(look: EarlierLook<T>, progress: UndoProgress): Promise<Result<T | undefined, GraphError>> => {
  const kept = keptOf(progress);
  if (!kept.ok) return kept;
  if (kept.value?.copyId !== undefined) return afterCopy(look, kept.value.copyId, kept.value);
  if (kept.value?.recent === true) return wait(look);
  if (kept.value === undefined && progress.complete) return ok(undefined);
  // It is not known if an earlier undo made the copy.
  const twin = await look.twin();
  if (!twin.ok) return twin;
  return twin.value === undefined ? ok(undefined) : stopped(look.code, look.found(twin.value, kept.value !== undefined));
};

/** `earlierWork` for the copy of a To Do task: a twin is a task with its title that came into the list after the change. */
export const earlierCopy = async (graph: WriteGraph, sought: SoughtCopy, progress: UndoProgress): Promise<Result<TodoTask | undefined, GraphError>> => {
  const { listId, title, since } = sought;
  const look: EarlierLook<TodoTask> = {
    ...sought,
    read: async (id) => readTask(graph, listId, id),
    twin: async () => findListed(graph, { path: `/me/todo/lists/${listId}/tasks?$top=100`, items: 'tasks', of: 'a To Do list', since, same: (task) => task['title'] === title }),
  };
  return earlierWork(look, progress);
};

/** Makes the copy with `make`, and keeps in the run journal how far it is. */
export const makeKept = async <T>(
  progress: UndoProgress,
  { work, code }: Pick<WorkWords, 'work' | 'code'>,
  make: (watch: CopyWatch) => Promise<Result<T, GraphError>>
): Promise<Result<T, GraphError>> => {
  const asked = await progress.keep({});
  if (!asked.ok) return stopped(code, `The run journal could not be written, so ${work.startsWith('undo') ? 'this undo' : 'this command'} did not start: ${asked.error.message}`);
  let made = false;
  const copy = await make(async (copyId, full) => {
    made = true;
    return progress.keep({ copyId, full });
  });
  if (!copy.ok && !made && !isUnanswered(copy.error)) await progress.keep({ ended: true });
  return copy;
};
