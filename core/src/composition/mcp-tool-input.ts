import { z } from 'zod';
import { didYouMean } from '../domain/closest-names.ts';

/*
 * The arguments of each MCP tool: the keys of its shape and no other. Zod drops
 * an unknown key in silence. So `dry-run` beside `params`, in the place of
 * `dryRun`, made a real write (MCP audit 2026-12-23, G1). A wrong name is now
 * refused before the tool runs, and `tools/list` shows
 * `additionalProperties: false`. The unknown keys inside `params` are for
 * reject-unknown-params.ts, which knows the options of the command.
 */

// `dry_run`, `DRY_RUN` and `dryRun` are all `dry-run`, the form that didYouMean compares.
const toKebab = (name: string): string =>
  name
    .replaceAll('_', '-')
    .replaceAll(/([a-z0-9])([A-Z])/g, '$1-$2')
    .toLowerCase();

const quoted = (names: ReadonlyArray<string>): string => names.map((name) => `\`${name}\``).join(', ');

const allowedText = (allowed: ReadonlyArray<string>): string => {
  if (allowed.length === 0) return ' This tool takes no arguments.';
  return ` The arguments are ${quoted(allowed)}.${allowed.includes('params') ? ' An option of the command goes inside `params`.' : ''}`;
};

const unknownArguments = (unknown: ReadonlyArray<string>, allowed: ReadonlyArray<string>): string => {
  const byKebab = new Map(allowed.map((name) => [toKebab(name), name]));
  const display = (kebab: string): string => quoted([byKebab.get(kebab) ?? kebab]);
  const one = unknown.length === 1;
  const suggestions = unknown.map((name) => didYouMean(toKebab(name), [...byKebab.keys()], one ? undefined : `For \`${name}\`, did you mean`, display));
  return `${quoted(unknown)} ${one ? 'is not an argument' : 'are not arguments'} of this tool, so nothing ran.${suggestions.join('')}${allowedText(allowed)}`;
};

/** The input schema of an MCP tool, which refuses each argument that the shape does not name. */
export const toolInput = <Shape extends z.ZodRawShape>(shape: Shape): z.ZodObject<Shape, z.core.$strict> =>
  z.strictObject(shape, { error: (issue) => (issue.code === 'unrecognized_keys' ? unknownArguments(issue.keys, Object.keys(shape)) : undefined) });
