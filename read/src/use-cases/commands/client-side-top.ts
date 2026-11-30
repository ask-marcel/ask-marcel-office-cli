import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';

/*
 * Graph ignores `$top` on some paths (QA 2026-11-26, R-1: `--top 1` gave 21
 * Planner tasks and 3 attachments). A command on such a path still sends
 * `$top`, then keeps the first `--top` items of the answer here and says so in
 * a `note`. With no `--top`, or when Graph returns `--top` items or fewer, the
 * answer is not changed.
 */

const TOP_IGNORED_SUMMARY =
  'Graph ignores `$top` on this path: with `--top N` the CLI keeps the first N items and adds a `note` that gives the number of items that Graph returned.';

const TOP_IGNORED_SHAPE = 'With `--top N`, when Graph returns more than N items, `value[]` holds the first N and a `note` says that the CLI made the cut.';

const cutNote = (returned: number, kept: number): string =>
  `Graph ignores \`$top\` on this path: it returned ${returned} items, and the CLI kept the first ${kept} (a client-side cut). Give no \`--top\` to get the ${returned} items. A next page, if there is one, starts after item ${returned}.`;

const isRecord = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object';

/** `top` is the `--top` that the schema of the command accepted: a positive whole number as text. */
const keepTop = (result: Result<unknown, GraphError>, top: string | undefined): Result<unknown, GraphError> => {
  if (!result.ok || top === undefined) return result;
  const body = result.value;
  if (!isRecord(body)) return result;
  const items = body['value'];
  const limit = Number.parseInt(top, 10);
  if (!Array.isArray(items) || items.length <= limit) return result;
  return ok({ ...body, value: items.slice(0, limit), note: cutNote(items.length, limit) });
};

export { keepTop, TOP_IGNORED_SHAPE, TOP_IGNORED_SUMMARY };
