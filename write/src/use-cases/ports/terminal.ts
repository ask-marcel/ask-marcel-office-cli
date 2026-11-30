import type { Result } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The terminal of a person, for the one command that asks questions: `config`
 * with no option (ADR 0006, decision 5). In production it is the standard input
 * and the standard error of the process (infra/terminal-readline.ts).
 */

/** The input ended: a pipe with no more lines, or Ctrl+D. */
export type TerminalError = { readonly type: 'closed' };

export type Terminal = {
  /** True when a person is there: the input and the output are both a terminal. */
  readonly interactive: boolean;
  /** Shows `text`, then gives the next line that the person types. */
  readonly ask: (text: string) => Promise<Result<string, TerminalError>>;
  /** Releases the input, so that the process can end. */
  readonly close: () => void;
};
