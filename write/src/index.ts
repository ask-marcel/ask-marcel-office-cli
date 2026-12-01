/*
 * Public library API of @ask-marcel/office-write (dist/index.js and
 * dist/index.d.ts), E4 of the package split:
 *
 * - `commands`: the 47 write commands, each on the write graph alone and behind
 *   the gate of ADR 0006: a command that changes the tenant runs only when the
 *   file of the user or the variable ASKMARCEL_WRITE_COMMANDS turns it on;
 * - `createWriteCommands({ enable })`: the same registry for a program that
 *   chooses in code, with the commands of `enable` on in addition;
 * - `createWriteGraph(tokens)`: the write graph (the basic tier: get, post,
 *   patch, put, delete) over a token source;
 * - `createEnvThenHelperTokenSource()`: the tier variables of this process,
 *   else the token helper of @ask-marcel/office-auth;
 * - `createWriteClient()`: the two above together, the same write graph that
 *   the write bin builds.
 *
 * This entry imports no logger, so dist/index.js carries no winston. Core is
 * private and never published: the build inlines its code, and its types reach
 * the published declarations only through re-exports such as the ones below
 * (docs/plans/2026-10-01-package-split.md, Library API per package).
 */

import type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
import type { Command as CoreCommand } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { libraryCommandsFor } from './composition/write-library-commands.ts';

export type { Result } from '@ask-marcel/office-core/domain/result.ts';
export { createWriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
export type { WriteGraph } from '@ask-marcel/office-core/infra/write-graph.ts';
export type { TokenSourceOptions } from '@ask-marcel/office-core/composition/token-source.ts';
export type { TokenSource } from '@ask-marcel/office-core/use-cases/ports/token-source.ts';

/** A write command: its meta and its run on the write graph. */
export type Command = CoreCommand<WriteGraph>;

export { createWriteCommands } from './composition/write-library-commands.ts';
export type { WriteCommandsOptions } from './composition/write-library-commands.ts';
/** The write commands behind the gate: `execute` of a command that is off, and the `apply` of its plan, return the error `write_command_off`. Their texts name the bins of the packages. */
export const commands: Readonly<Record<string, Command>> = libraryCommandsFor();
export { createEnvThenHelperTokenSource } from './composition/write-token-source.ts';
export { createWriteClient } from './composition/write-client.ts';
