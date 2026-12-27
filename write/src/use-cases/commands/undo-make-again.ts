import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoProgress } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { isGraphId } from '../../domain/graph-id.ts';
import type { CopyWatch } from './todo-copy.ts';
import type { EarlierLook, Listed } from './todo-earlier-undo.ts';
import { earlierWork, findListed, makeKept, NO_PROGRESS, sinceRun } from './todo-earlier-undo.ts';

/*
 * The one way in which an undo makes a deleted thing again: a step, a file, a
 * calendar draft, a Planner bucket or task. An undo that was killed after its
 * request and before the run journal had the change as undone made the thing a
 * second time at the next undo. So it keeps in the journal how far it is, and
 * the next undo names the thing that is there already. When it is not sure if
 * the thing was made, it looks for one with the same name that is not older
 * than the run, changes nothing when there is one, and names it.
 */

/** What an undo made: its id, when Graph gave one, and the part that could not be made. */
export type Made = { readonly id?: GraphId; readonly more?: Readonly<Record<string, string>> };

/** A deleted thing that an undo makes again. */
export type LostThing = {
  /** Its kind (`step`), and where it is (`task t in list l`), for the message. */
  readonly noun: string;
  readonly place: string;
  /** What to do when the thing that was found is another one, so that this undo can run. */
  readonly ifOther: string;
  /** The path of the thing `id`. */
  readonly pathOf: (id: GraphId) => string;
  /** Where to look for it, and what makes a thing the same. */
  readonly listed: Omit<Listed, 'since'>;
  /** Makes it. One that needs more than one write tells `watch` its id after the first. */
  readonly make: (watch: CopyWatch) => Promise<Result<Made, GraphError>>;
};

/** The words for a thing that takes another name for a moment, and for a file, which cannot. */
export const RENAME = 'give it another name, run this undo again, and give it its name back';
export const TAKE_AWAY = 'save it, take it away, run this undo again, and attach it again';

const lookOf = (graph: WriteGraph, { noun, place, ifOther, pathOf, listed }: LostThing, progress: UndoProgress): EarlierLook<Made> => ({
  work: 'undo of this change',
  code: 'undo_not_finished',
  found: (id, known) => {
    const why = known ? 'An earlier undo of this change did not finish, and' : `A ${noun} with the same name is there. An earlier undo of this change can have been stopped, so`;
    return `${why} the ${noun} can be there again already (${noun} ${id} in ${place}). This undo makes no second one. Look at it. If it is complete, nothing is left to undo. If it is not complete, delete it and run this undo again. If it is another ${noun}, ${ifOther}.`;
  },
  read: async (id) => {
    const read = await graph.get(pathOf(id));
    return read.ok ? ok({ id }) : read;
  },
  twin: async () => findListed(graph, { ...listed, since: sinceRun(progress) }),
});

/** Makes the thing again, or names the one that an earlier undo made. */
export const makeAgain = async (graph: WriteGraph, thing: LostThing, progress: UndoProgress = NO_PROGRESS): Promise<Result<Made, GraphError>> => {
  const look = lookOf(graph, thing, progress);
  const earlier = await earlierWork(look, progress);
  if (!earlier.ok) return earlier;
  if (earlier.value !== undefined) return ok(earlier.value);
  return makeKept(progress, look, async (watch) => {
    const made = await thing.make(watch);
    if (made.ok && made.value.id !== undefined) await watch(made.value.id, made.value.more === undefined);
    return made;
  });
};

/** What was made, of the id of an answer of Graph; no id when it is not one. */
export const madeOf = (id: unknown): Made => (typeof id === 'string' && isGraphId(id) ? { id } : {});
