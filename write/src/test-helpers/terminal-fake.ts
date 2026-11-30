import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Terminal } from '../use-cases/ports/terminal.ts';

/**
 * A terminal with a person who types `answers`, one for each question; after
 * the last one, the input is closed. `shown` holds each text that the code
 * showed, and `closes` counts the releases of the input.
 */
export type TerminalFake = Terminal & { readonly shown: string[]; readonly closes: () => number };

export const createTerminalFake = (answers: ReadonlyArray<string>, interactive = true): TerminalFake => {
  const shown: string[] = [];
  let closes = 0;
  return {
    interactive,
    shown,
    closes: () => closes,
    ask: async (text) => {
      shown.push(text);
      const answer = answers[shown.length - 1];
      return answer === undefined ? err({ type: 'closed' }) : ok(answer);
    },
    close: () => {
      closes += 1;
    },
  };
};
