import type { GraphError } from '../../domain/graph-error.ts';
import type { Result } from '../../domain/result.ts';
import { err, ok } from '../../domain/result.ts';
import { fillNames, fillNamesIn } from './bin-names.ts';
import type { NameSource } from './bin-names.ts';
import type { Command, CommandMeta } from './command-types.ts';
import { withNamedErrors } from './named-graph.ts';
import type { LocalFileReader } from './read-local-file.ts';
import type { AppliedWrite, BoundPlan } from './write-plan.ts';

/*
 * The registry of a library entry. On the CLI and on MCP, the shell fills the
 * bin placeholders (`{bin}`, `{auth-bin}`, `{read-bin}`, `{write-bin}`) when it
 * prints. A program that uses the library reads the texts of a command with no
 * shell between them, so this registry fills them: the message of each error,
 * also of one inside an answer, the texts of the meta, and the `note` of an answer.
 */

type Outcome<T> = Result<T, GraphError>;

const filledError = (error: GraphError, names: NameSource): GraphError => ({ ...error, message: fillNames(error.message, names) });

// Only the `note`, which the command wrote itself. The other fields can be
// data from Graph, and a document or a mail can hold the text `{bin}`. An
// answer that is not a record has no note.
const filledAnswer = (value: unknown, names: NameSource): unknown => {
  const note = (value as { readonly note?: unknown } | null | undefined)?.note;
  return typeof note === 'string' ? { ...(value as object), note: fillNames(note, names) } : value;
};

const filledResult = (result: Outcome<unknown>, names: NameSource): Outcome<unknown> => (result.ok ? ok(filledAnswer(result.value, names)) : err(filledError(result.error, names)));

const filledWrite = (applied: Outcome<AppliedWrite>, names: NameSource): Outcome<AppliedWrite> =>
  applied.ok ? ok({ ...applied.value, value: filledAnswer(applied.value.value, names) }) : err(filledError(applied.error, names));

const filledPlan = (planned: Outcome<BoundPlan>, names: NameSource): Outcome<BoundPlan> =>
  planned.ok ? ok({ ...planned.value, apply: async (notes) => filledWrite(await planned.value.apply(notes), names) }) : err(filledError(planned.error, names));

const filledCommand = <G>(command: Command<G>, names: NameSource): Command<G> => {
  const { executeLocal, plan } = command;
  return {
    ...command,
    meta: fillNamesIn(command.meta, names) as CommandMeta,
    execute: async (graph, params, files) => filledResult(await command.execute(withNamedErrors(graph, names), params, files), names),
    ...(executeLocal === undefined ? {} : { executeLocal: async (fs, params) => filledResult(await executeLocal(fs, params), names) }),
    ...(plan === undefined
      ? {}
      : { plan: async (graph: G, params: Record<string, string>, files?: LocalFileReader) => filledPlan(await plan(withNamedErrors(graph, names), params, files), names) }),
  };
};

/** The registry with the bin names of `names` in the texts that a program reads: the errors, the meta, and the `note` of an answer. */
export const withFilledNames = <G>(registry: Readonly<Record<string, Command<G>>>, names: NameSource): Readonly<Record<string, Command<G>>> =>
  Object.fromEntries(Object.entries(registry).map(([name, command]) => [name, filledCommand(command, names)]));
