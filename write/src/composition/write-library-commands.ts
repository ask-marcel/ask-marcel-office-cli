/*
 * The registry of the library entry (ADR 0006): the 47 write commands, each
 * behind the gate. `execute` of a command that is off returns the error
 * `write_command_off` before any token and any Graph call. `plan` passes, as
 * `--dry-run` does on the CLI, because a plan makes no write: the write of the
 * plan (`apply`) is behind the gate. A command is on
 * when the file of the user, the variable ASKMARCEL_WRITE_COMMANDS or the
 * program (`createWriteCommands({ enable })`) names it. The switches are read at
 * each call, so a change of the file needs no new registry. This module imports
 * no logger, so the library bundle carries no winston.
 */
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import type { Command } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { withFilledNames } from '@ask-marcel/office-core/use-cases/commands/filled-commands.ts';
import type { BoundPlan } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import { commands } from '../use-cases/commands/write-commands.ts';
import { checkCommand } from '../use-cases/switches/check-command.ts';
import { WRITE_PACKAGE_NAMES } from './write-package-names.ts';
import type { WriteSwitchesOptions } from './write-switches.ts';
import { buildWriteSwitches } from './write-switches.ts';

type WriteCommand = Command<WriteGraph>;
type WriteRegistry = Readonly<Record<string, WriteCommand>>;

/** What a program gives to choose in code. */
export type WriteCommandsOptions = {
  /** The commands to turn on, in addition to the file and the variable: command names, group names or `all`, as a list or as text with commas. */
  readonly enable?: string | ReadonlyArray<string>;
};

// Runs `run` only when the gate passes the command; the refusal of the gate is the error of the command.
const behindGate = async <T>(name: string, options: WriteSwitchesOptions, run: () => Promise<Result<T, GraphError>>): Promise<Result<T, GraphError>> => {
  const verdict = await checkCommand(buildWriteSwitches(options), { name, surface: 'library', dryRun: false });
  return verdict.ok ? run() : err({ type: 'validation_error', code: verdict.error.code, message: verdict.error.message });
};

// The plan as it is, with its write behind the gate: the gate is asked when the program calls `apply`.
const withGatedApply = (name: string, options: WriteSwitchesOptions, planned: Result<BoundPlan, GraphError>): Result<BoundPlan, GraphError> =>
  planned.ok ? ok({ ...planned.value, apply: async (notes) => behindGate(name, options, async () => planned.value.apply(notes)) }) : planned;

const gatedCommand = (name: string, command: WriteCommand, options: WriteSwitchesOptions): WriteCommand => {
  const { plan } = command;
  return {
    ...command,
    execute: async (graph, params, files) => behindGate(name, options, async () => command.execute(graph, params, files)),
    ...(plan === undefined ? {} : { plan: async (graph, params, files) => withGatedApply(name, options, await plan(graph, params, files)) }),
  };
};

/** The write registry behind the gate of these switches. Each option not given takes the value of this process. */
export const gatedCommandsFor = (options: WriteSwitchesOptions = {}): WriteRegistry =>
  Object.fromEntries(Object.entries(commands).map(([name, command]) => [name, gatedCommand(name, command, options)]));

/**
 * The registry of the library entry: behind the gate, and with the bin names of
 * the three packages in the texts that a program reads (the message of an
 * error, the meta, the `note` of an answer). No shell fills them for a program.
 */
export const libraryCommandsFor = (options: WriteSwitchesOptions = {}): WriteRegistry => withFilledNames(gatedCommandsFor(options), WRITE_PACKAGE_NAMES);

/** The write registry for a program that chooses in code: the commands of `enable` are on, with those of the file and of the variable. */
export const createWriteCommands = (options: WriteCommandsOptions = {}): WriteRegistry => {
  const { enable } = options;
  return libraryCommandsFor(enable === undefined ? {} : { enabledInCode: typeof enable === 'string' ? enable : enable.join(',') });
};
