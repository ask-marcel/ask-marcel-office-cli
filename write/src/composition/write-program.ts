/*
 * The CLI of the write package: the core CLI builder (`buildCliShell`) given
 * the write package (`write-package.ts`). It runs on the write graph alone. It
 * has no sign-in command (the auth package signs in), and `mcp` is not a
 * commander command: the bin serves it before commander runs. With the run
 * journal (`runs`, write-runs.ts), each draft command gets a run id and the CLI
 * has `undo <runId> [--apply]`. The switches (`switches`, write-switches.ts)
 * are required: a command that changes the tenant runs only when it is on
 * (ADR 0006). The undo is not behind that gate. `config` shows and changes the
 * switches (config-shells.ts).
 */
import type { Command } from 'commander';
import type { CliShellDeps } from '@ask-marcel/office-core/composition/cli-shell.ts';
import { buildCliShell } from '@ask-marcel/office-core/composition/cli-shell.ts';
import { addUndoCommand } from '@ask-marcel/office-core/composition/undo-shells.ts';
import type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import { withNamedErrors } from '@ask-marcel/office-core/use-cases/commands/named-graph.ts';
import { undoHandlers } from '../use-cases/commands/write-commands.ts';
import type { Terminal } from '../use-cases/ports/terminal.ts';
import type { SwitchDeps } from '../use-cases/switches/read-switches.ts';
import { addConfigCommand } from './config-shells.ts';
import { commandPackage } from './write-package.ts';
import { createWriteGate } from './write-switches.ts';

type BuildWriteCliDeps = Omit<CliShellDeps<WriteGraph>, 'commandPackage' | 'addLifecycleCommands' | 'gate'> & {
  readonly switches: SwitchDeps;
  /** The terminal of the person, for `config` with no option. Without it, `config` prints the list and asks nothing. */
  readonly terminal?: Terminal;
};

const buildWriteCli = (deps: BuildWriteCliDeps): Command => {
  const { runs, graph, switches, terminal, ...shell } = deps;
  const config = { switches, ...(terminal === undefined ? {} : { terminal }) };
  const addLifecycleCommands: CliShellDeps<WriteGraph>['addLifecycleCommands'] = (program, output) => {
    addConfigCommand(program, output, config);
    if (runs !== undefined) addUndoCommand(program, output, { runs, graph: withNamedErrors(graph, commandPackage), handlers: undoHandlers });
  };
  return buildCliShell({ ...shell, graph, commandPackage, gate: createWriteGate(switches), addLifecycleCommands, ...(runs === undefined ? {} : { runs }) });
};

export { buildWriteCli };
export type { BuildWriteCliDeps };
