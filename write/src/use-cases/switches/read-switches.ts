import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SwitchSet, SwitchState } from '../../domain/command-switches.ts';
import { parseSwitchValues, switchStates } from '../../domain/command-switches.ts';
import type { SwitchStore } from '../ports/switch-store.ts';

/*
 * The state of each write command with a switch (ADR 0006), from the three
 * places that can turn one on: the file of the user, the environment variable
 * of the process, and the option of a program that uses the library.
 */

/** The environment variable that turns commands on for one process: the values of `config --enable`. */
export const SWITCH_VARIABLE = 'ASKMARCEL_WRITE_COMMANDS';

const CODE_OPTION = 'createWriteCommands({ enable })';

export type SwitchDeps = {
  readonly set: SwitchSet;
  readonly store: SwitchStore;
  /** The bin that a message names in a config call. */
  readonly binName: string;
  /** The value of ASKMARCEL_WRITE_COMMANDS, when the process has one. */
  readonly environment?: string;
  /** The value that a program gave to `createWriteCommands({ enable })`. */
  readonly enabledInCode?: string;
};

/** A value of the variable or of the program that names something that is not a switch. */
export type SwitchValueFailure = { readonly code: 'write_commands_value_invalid'; readonly source: 'validation'; readonly message: string };

/**
 * The state of each command, the names that the file holds (a name that is not
 * a command of this version included), and the names that the variable or the
 * program turns on for this process. `fileProblem` says why the file turns no
 * command on, when it cannot be read.
 */
export type SwitchReport = {
  readonly states: ReadonlyArray<SwitchState>;
  readonly fileNames: ReadonlyArray<string>;
  readonly processNames: ReadonlyArray<string>;
  readonly fileProblem?: string;
};

// The names that one place of the process turns on. A value with no text is a value that is not set.
const namesFrom = (origin: string, value: string | undefined, set: SwitchSet): Result<ReadonlyArray<string>, SwitchValueFailure> => {
  if (value === undefined || value.trim() === '') return ok([]);
  const parsed = parseSwitchValues(value, set);
  return parsed.ok ? parsed : err({ code: 'write_commands_value_invalid', source: 'validation', message: `${origin}: ${parsed.error.message}` });
};

export const readSwitches = async (deps: SwitchDeps): Promise<Result<SwitchReport, SwitchValueFailure>> => {
  const fromVariable = namesFrom(SWITCH_VARIABLE, deps.environment, deps.set);
  if (!fromVariable.ok) return fromVariable;
  const fromCode = namesFrom(CODE_OPTION, deps.enabledInCode, deps.set);
  if (!fromCode.ok) return fromCode;
  // A file that cannot be read turns no command on (fail closed); the report says why.
  const file = await deps.store.load();
  const fileNames = file.ok ? file.value : [];
  const processNames = [...fromVariable.value, ...fromCode.value];
  const report = { states: switchStates(deps.set, fileNames, processNames), fileNames, processNames };
  return ok(file.ok ? report : { ...report, fileProblem: file.error.message });
};
