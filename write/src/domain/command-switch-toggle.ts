import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SwitchSet, SwitchValueError } from './command-switches.ts';
import { parseSwitchValues } from './command-switches.ts';

/*
 * The answer of the user to the numbered list of `config` on a terminal
 * (ADR 0006, decision 5): numbers of the list, command names, group names or
 * `all`, with spaces or commas between them. Each item changes the state of
 * its commands. A group, or `all`, goes on when one of its commands is off,
 * and off when all are on.
 */

// The commands of one item of the answer: the command of a number, or those of a name.
const commandsOf = (item: string, set: SwitchSet): Result<ReadonlyArray<string>, SwitchValueError> => {
  if (!/^\d+$/.test(item)) return parseSwitchValues(item, set);
  const found = set.switches[Number(item) - 1];
  if (found !== undefined) return ok([found.name]);
  return err({ type: 'unknown_name', message: `\`${item}\` is not a number of the list: the numbers are 1 to ${set.switches.length}.` });
};

// All on when one is off; all off when all are on.
const flip = (enabled: ReadonlySet<string>, names: ReadonlyArray<string>): ReadonlySet<string> => {
  const allOn = names.every((name) => enabled.has(name));
  return new Set(allOn ? [...enabled].filter((name) => !names.includes(name)) : [...enabled, ...names]);
};

/** The commands that are on after the answer, in the order of the list. A bad item changes nothing. */
export const toggleSwitches = (set: SwitchSet, enabled: ReadonlyArray<string>, answer: string): Result<ReadonlyArray<string>, SwitchValueError> => {
  // Two separators in sequence give an empty item, which the filter removes.
  const items = answer.split(/[\s,]/).filter((item) => item !== '');
  if (items.length === 0) return parseSwitchValues('', set);
  let next: ReadonlySet<string> = new Set(enabled);
  for (const item of items) {
    const names = commandsOf(item, set);
    if (!names.ok) return names;
    next = flip(next, names.value);
  }
  return ok(set.switches.filter((entry) => next.has(entry.name)).map((entry) => entry.name));
};
