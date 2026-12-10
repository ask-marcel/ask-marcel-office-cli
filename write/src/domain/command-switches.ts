import { didYouMean } from '@ask-marcel/office-core/domain/closest-names.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The switches of the write commands (docs/adr/0006-write-commands-off-by-default.md).
 * Each command that changes the tenant has a switch, off by default, and is in
 * one group. A PDF conversion (`transient-upload`) leaves nothing in the tenant:
 * it is always on and has no switch. Pure: the file and the environment variable
 * that hold the choice are read elsewhere (use-cases/switches).
 */

/** The groups, in the order that a list shows them. With `all`, they are the names that turn many commands on or off. */
export const SWITCH_GROUPS = ['mail-drafts', 'mail-state', 'todo', 'planner', 'calendar', 'drive'] as const;
export type SwitchGroup = (typeof SWITCH_GROUPS)[number];

/** The name that stands for each command with a switch. */
export const ALL_SWITCHES = 'all';

/** What the group rule reads of a command of the registry. */
export type CommandFacts = { readonly name: string; readonly category: string; readonly effect: string };

export type Switch = { readonly name: string; readonly group: SwitchGroup; readonly effect: string };

/** The commands with a switch, group by group, and the writes that are always on. */
export type SwitchSet = { readonly switches: ReadonlyArray<Switch>; readonly alwaysOn: ReadonlyArray<string> };

export type SwitchState = Switch & { readonly state: 'on' | 'off'; readonly source: 'file' | 'environment' | 'default' };

export type SwitchValueError = { readonly type: 'unknown_name' | 'always_on' | 'no_name'; readonly message: string };

// The rule gives a group to any command, so a new command is never in no group.
const groupOf = (command: CommandFacts): SwitchGroup => {
  if (command.category === 'calendar') return 'calendar';
  if (command.category === 'drive') return 'drive';
  if (command.name.includes('planner')) return 'planner';
  if (command.category === 'tasks') return 'todo';
  return command.name.includes('draft') ? 'mail-drafts' : 'mail-state';
};

const groupRank = (item: Switch): number => SWITCH_GROUPS.indexOf(item.group);

export const switchSetOf = (commands: ReadonlyArray<CommandFacts>): SwitchSet => {
  const writes = commands.filter((command) => command.effect !== 'read');
  const switches = writes.filter((command) => command.effect !== 'transient-upload').map((command) => ({ name: command.name, group: groupOf(command), effect: command.effect }));
  return {
    // A stable sort: inside a group, the commands keep the order of the registry.
    switches: switches.toSorted((a, b) => groupRank(a) - groupRank(b)),
    alwaysOn: writes.filter((command) => command.effect === 'transient-upload').map((command) => command.name),
  };
};

const GROUP_LIST = `${SWITCH_GROUPS.slice(0, -1).join(', ')} and ${SWITCH_GROUPS.at(-1)}`;

const unknownName = (name: string, set: SwitchSet): SwitchValueError => {
  if (set.alwaysOn.includes(name)) return { type: 'always_on', message: `\`${name}\` is always on: it leaves nothing in Microsoft 365, so it has no switch.` };
  const candidates = [...set.switches.map((item) => item.name), ...SWITCH_GROUPS, ALL_SWITCHES];
  return {
    type: 'unknown_name',
    message: `\`${name}\` is not a command with a switch, not a group and not \`${ALL_SWITCHES}\`.${didYouMean(name, candidates)} The groups are ${GROUP_LIST}.`,
  };
};

// The commands that one name stands for: all of them, those of a group, or the command itself.
const namesOf = (name: string, set: SwitchSet): ReadonlyArray<string> =>
  set.switches.filter((item) => name === ALL_SWITCHES || item.group === name || item.name === name).map((item) => item.name);

/** The command names of a value such as `create-mail-draft,planner`: one time each, in the order of the groups. */
export const parseSwitchValues = (raw: string, set: SwitchSet): Result<ReadonlyArray<string>, SwitchValueError> => {
  const typed = raw
    .split(',')
    .map((part) => part.trim())
    .filter((part) => part !== '');
  if (typed.length === 0) return err({ type: 'no_name', message: `Give one name or more: command names, group names or \`${ALL_SWITCHES}\`, with a comma between them.` });
  const unknown = typed.find((name) => namesOf(name, set).length === 0);
  if (unknown !== undefined) return err(unknownName(unknown, set));
  const wanted = new Set(typed.flatMap((name) => namesOf(name, set)));
  return ok(set.switches.filter((item) => wanted.has(item.name)).map((item) => item.name));
};

const sourceOf = (name: string, onInFile: ReadonlyArray<string>, onInEnvironment: ReadonlyArray<string>): SwitchState['source'] => {
  if (onInFile.includes(name)) return 'file';
  return onInEnvironment.includes(name) ? 'environment' : 'default';
};

/** The state of each command: on when the file or the environment variable names it. A name that is not a command is ignored. */
export const switchStates = (set: SwitchSet, onInFile: ReadonlyArray<string>, onInEnvironment: ReadonlyArray<string>): ReadonlyArray<SwitchState> =>
  set.switches.map((item) => {
    const source = sourceOf(item.name, onInFile, onInEnvironment);
    return { ...item, state: source === 'default' ? 'off' : 'on', source };
  });
