import { fillNames } from './bin-names.ts';
import type { NameSource } from './bin-names.ts';

/*
 * A command can put an error of its graph inside an answer that succeeded: the
 * error of one link, a missing part, a note, the reason of a failed change. The
 * renderer fills the bin placeholders of a failure only, because the data of an
 * answer can be a mail that holds the text `{bin}`. So the graph itself gives
 * each error with the names filled, and its answers as they are.
 */

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null;

const filledIn = (error: Record<string, unknown>, names: NameSource): Record<string, unknown> =>
  Object.fromEntries(Object.entries(error).map(([key, value]) => [key, (key === 'message' || key === 'hint') && typeof value === 'string' ? fillNames(value, names) : value]));

const withFilledError = (result: unknown, names: NameSource): unknown =>
  isRecord(result) && result['ok'] === false && isRecord(result['error']) ? { ...result, error: filledIn(result['error'], names) } : result;

/** The same graph, whose errors name the bins of `names` in the place of the placeholders. */
export const withNamedErrors = <G>(graph: G, names: NameSource): G => {
  if (!isRecord(graph)) return graph;
  const members = Object.entries(graph).map(([name, member]) => [
    name,
    typeof member === 'function' ? async (...given: ReadonlyArray<unknown>): Promise<unknown> => withFilledError(await member(...given), names) : member,
  ]);
  return Object.fromEntries(members) as G;
};
