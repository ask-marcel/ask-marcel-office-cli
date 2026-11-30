import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SwitchSet, SwitchState } from '../../domain/command-switches.ts';
import { parseSwitchValues } from '../../domain/command-switches.ts';
import { readSwitches } from './read-switches.ts';
import type { SwitchDeps, SwitchReport, SwitchValueFailure } from './read-switches.ts';

/*
 * What `config` does (ADR 0006): the list of the commands with a switch, each
 * with its state and where the state comes from, and the change that turns
 * commands on or off in the file of the user. A change never touches the
 * variable of the process, so a command that the variable names stays on.
 */

/** The state of each command with a switch, and the counts. `warning` is there when the file could not be read. */
export type SwitchListing = {
  readonly file: string;
  readonly on: number;
  readonly off: number;
  readonly commands: ReadonlyArray<SwitchState>;
  readonly warning?: string;
};

/** One change: `reset` first (each command off), then `enable`, then `disable`. The values are those of `config --enable`. */
export type SwitchChange = { readonly reset?: boolean; readonly enable?: string; readonly disable?: string };

export type SwitchChangeFailure = SwitchValueFailure | { readonly code: 'switch_file_failed'; readonly source: 'cli'; readonly message: string };

const listingOf = (deps: SwitchDeps, report: SwitchReport, warning: string | undefined): SwitchListing => {
  const on = report.states.filter((item) => item.state === 'on').length;
  return { file: deps.store.path, on, off: report.states.length - on, commands: report.states, ...(warning === undefined ? {} : { warning }) };
};

const unreadableWarning = (deps: SwitchDeps, fileProblem: string | undefined): string | undefined =>
  fileProblem === undefined
    ? undefined
    : `The file of the switches turns no command on, because it cannot be read: ${fileProblem}. \`${deps.binName} config --enable <names>\` writes it again.`;

export const listSwitches = async (deps: SwitchDeps): Promise<Result<SwitchListing, SwitchValueFailure>> => {
  const report = await readSwitches(deps);
  return report.ok ? ok(listingOf(deps, report.value, unreadableWarning(deps, report.value.fileProblem))) : report;
};

// The names of one option; nothing when the option is not given.
const optionNames = (option: 'enable' | 'disable', value: string | undefined, set: SwitchSet): Result<ReadonlyArray<string>, SwitchValueFailure> => {
  if (value === undefined) return ok([]);
  const parsed = parseSwitchValues(value, set);
  return parsed.ok ? parsed : err({ code: 'write_commands_value_invalid', source: 'validation', message: `${option}: ${parsed.error.message}` });
};

// The names that the file holds after the change. A name that is not a command of this version stays, except on a reset.
const namesAfter = (set: SwitchSet, fileNames: ReadonlyArray<string>, change: SwitchChange): Result<ReadonlyArray<string>, SwitchValueFailure> => {
  const enable = optionNames('enable', change.enable, set);
  if (!enable.ok) return enable;
  const disable = optionNames('disable', change.disable, set);
  if (!disable.ok) return disable;
  const before = change.reset === true ? [] : fileNames;
  const wanted = [...before, ...enable.value].filter((name) => !disable.value.includes(name));
  const known = set.switches.map((item) => item.name);
  // The commands of this version in the order of the list, then each other name that stays.
  return ok([...known.filter((name) => wanted.includes(name)), ...wanted.filter((name) => !known.includes(name))]);
};

const replacedWarning = (fileProblem: string | undefined): string | undefined =>
  fileProblem === undefined ? undefined : `The file of the switches could not be read (${fileProblem}). It now holds only the commands of this change.`;

// Saves the names, then gives the new list.
const saveAndList = async (deps: SwitchDeps, before: SwitchReport, names: ReadonlyArray<string>): Promise<Result<SwitchListing, SwitchChangeFailure>> => {
  const saved = await deps.store.save(names);
  if (!saved.ok) return err({ code: 'switch_file_failed', source: 'cli', message: saved.error.message });
  const after = await readSwitches(deps);
  return after.ok ? ok(listingOf(deps, after.value, replacedWarning(before.fileProblem))) : after;
};

export const changeSwitches = async (deps: SwitchDeps, change: SwitchChange): Promise<Result<SwitchListing, SwitchChangeFailure>> => {
  const before = await readSwitches(deps);
  if (!before.ok) return before;
  const names = namesAfter(deps.set, before.value.fileNames, change);
  return names.ok ? saveAndList(deps, before.value, names.value) : names;
};

/** Makes `enabled` the commands that are on in the file: the result of the terminal session. A name that is not a command of this version stays. */
export const replaceSwitches = async (deps: SwitchDeps, enabled: ReadonlyArray<string>): Promise<Result<SwitchListing, SwitchChangeFailure>> => {
  const before = await readSwitches(deps);
  if (!before.ok) return before;
  const known = deps.set.switches.map((item) => item.name);
  const names = [...known.filter((name) => enabled.includes(name)), ...before.value.fileNames.filter((name) => !known.includes(name))];
  return saveAndList(deps, before.value, names);
};
