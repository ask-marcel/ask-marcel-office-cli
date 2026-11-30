import { createInterface } from 'node:readline';
import type { Interface } from 'node:readline';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Terminal } from '../use-cases/ports/terminal.ts';

/*
 * The terminal of `config` on two streams, by default the standard input and
 * the standard error of the process: the questions go to stderr, so stdout
 * holds only the answer of the command. The line reader is made at the first question, so a
 * command that asks nothing never touches the input. It is not in terminal
 * mode: the terminal of the person does the echo and the line editing, and a
 * pipe gives its lines as they are. Lines that come together are kept in order.
 */

type TextInput = NodeJS.ReadableStream & { readonly isTTY?: boolean };
type TextOutput = NodeJS.WritableStream & { readonly isTTY?: boolean };

export const createReadlineTerminal = (input: TextInput = process.stdin, output: TextOutput = process.stderr): Terminal => {
  let reader: Interface | undefined;
  let lines: AsyncIterator<string> | undefined;
  const nextLine = async (): Promise<IteratorResult<string>> => {
    reader ??= createInterface({ input, terminal: false });
    lines ??= reader[Symbol.asyncIterator]();
    return lines.next();
  };
  return {
    interactive: input.isTTY === true && output.isTTY === true,
    ask: async (text) => {
      output.write(text);
      const next = await nextLine();
      return next.done === true ? err({ type: 'closed' }) : ok(next.value);
    },
    close: () => {
      reader?.close();
    },
  };
};
