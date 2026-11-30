import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { toggleSwitches } from '../../domain/command-switch-toggle.ts';
import type { Switch } from '../../domain/command-switches.ts';
import type { Terminal } from '../ports/terminal.ts';
import { listSwitches, replaceSwitches } from './change-switches.ts';
import type { SwitchChangeFailure, SwitchListing } from './change-switches.ts';
import { readSwitches, SWITCH_VARIABLE } from './read-switches.ts';
import type { SwitchDeps, SwitchReport } from './read-switches.ts';

/*
 * `config` with no option on a terminal (ADR 0006, decision 5): the commands
 * with a switch as a numbered list by group. The person types numbers, command
 * names, a group name or `all` to turn items on or off, then `save` or
 * `cancel`. Nothing is written before `save`.
 */

/** The list after the session; `saved` is false when the person stopped with no change. */
export type SessionOutcome = SwitchListing & { readonly saved: boolean };

const HELP = [
  'Type numbers, command names, a group name or `all` to turn items on or off, with spaces or commas between them.',
  'Type `save` to save, or `cancel` to stop with no change.',
  '> ',
];

// What the list shows: the commands, where the choice is, and the commands that the variable keeps on.
type View = { readonly deps: SwitchDeps; readonly report: SwitchReport; readonly terminal: Terminal };

const rowOf = (view: View, item: Switch, index: number, pending: ReadonlyArray<string>): ReadonlyArray<string> => {
  const heading = view.deps.set.switches[index - 1]?.group === item.group ? [] : ['', item.group];
  const mark = view.report.processNames.includes(item.name) ? `   (on in this process: ${SWITCH_VARIABLE})` : '';
  return [...heading, `${String(index + 1).padStart(4)}. [${pending.includes(item.name) ? 'on ' : 'off'}] ${item.name}${mark}`];
};

const screenOf = (view: View, pending: ReadonlyArray<string>, message: string): string =>
  [
    `Write commands that change Microsoft 365. The choice is in ${view.deps.store.path}`,
    ...view.deps.set.switches.flatMap((item, index) => rowOf(view, item, index, pending)),
    '',
    ...(message === '' ? [] : [message]),
    ...HELP,
  ].join('\n');

// Asks until `save` (the commands that are on) or until `cancel` or the end of the input (undefined).
const converse = async (view: View, pending: ReadonlyArray<string>, message: string): Promise<ReadonlyArray<string> | undefined> => {
  const answer = await view.terminal.ask(screenOf(view, pending, message));
  const word = answer.ok ? answer.value.trim().toLowerCase() : 'cancel';
  if (word === 'cancel') return undefined;
  if (word === 'save') return pending;
  if (word === '') return converse(view, pending, '');
  const toggled = toggleSwitches(view.deps.set, pending, word);
  return toggled.ok ? converse(view, toggled.value, '') : converse(view, pending, toggled.error.message);
};

const unreadableNote = (fileProblem: string | undefined): string =>
  fileProblem === undefined ? '' : `The file cannot be read (${fileProblem}), so each command is off. \`save\` writes the file again.`;

const withSaved = (listing: Result<SwitchListing, SwitchChangeFailure>, saved: boolean): Result<SessionOutcome, SwitchChangeFailure> =>
  listing.ok ? ok({ ...listing.value, saved }) : listing;

const converseAndSave = async (deps: SwitchDeps, terminal: Terminal): Promise<Result<SessionOutcome, SwitchChangeFailure>> => {
  const report = await readSwitches(deps);
  if (!report.ok) return report;
  const onInFile = report.value.states.filter((item) => report.value.fileNames.includes(item.name)).map((item) => item.name);
  const chosen = await converse({ deps, report: report.value, terminal }, onInFile, unreadableNote(report.value.fileProblem));
  return chosen === undefined ? withSaved(await listSwitches(deps), false) : withSaved(await replaceSwitches(deps, chosen), true);
};

export const runConfigSession = async (deps: SwitchDeps, terminal: Terminal): Promise<Result<SessionOutcome, SwitchChangeFailure>> => {
  const outcome = await converseAndSave(deps, terminal);
  terminal.close();
  return outcome;
};
