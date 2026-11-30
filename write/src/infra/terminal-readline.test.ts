import { describe, expect, it } from 'bun:test';
import { PassThrough } from 'node:stream';
import { createReadlineTerminal } from './terminal-readline.ts';

/*
 * The terminal on two streams, as `config` uses the standard input and the
 * standard error of the process: it shows a text, then gives the next line of
 * the input.
 */

const streams = (
  tty: { readonly input?: boolean; readonly output?: boolean } = {}
): { readonly input: PassThrough; readonly output: PassThrough; readonly shown: () => string } => {
  const input = Object.assign(new PassThrough(), { isTTY: tty.input === true });
  const output = Object.assign(new PassThrough(), { isTTY: tty.output === true });
  let shown = '';
  output.on('data', (chunk: Buffer) => {
    shown += chunk.toString();
  });
  return { input, output, shown: () => shown };
};

describe('the terminal on the streams of the process', () => {
  it('is interactive only when the input and the output are both a terminal', () => {
    const pair = (input: boolean, output: boolean): boolean => {
      const { input: i, output: o } = streams({ input, output });
      return createReadlineTerminal(i, o).interactive;
    };

    expect([pair(true, true), pair(true, false), pair(false, true), pair(false, false)]).toStrictEqual([true, false, false, false]);
  });

  it('shows the text, then gives each typed line in order, also lines that came together', async () => {
    const { input, output, shown } = streams();
    const terminal = createReadlineTerminal(input, output);
    input.write('1 2\nsave\n');

    expect(await terminal.ask('first> ')).toStrictEqual({ ok: true, value: '1 2' });
    expect(await terminal.ask('second> ')).toStrictEqual({ ok: true, value: 'save' });
    expect(shown()).toBe('first> second> ');
    terminal.close();
  });

  it('says that the input is closed when it ends with no line', async () => {
    const { input, output } = streams();
    const terminal = createReadlineTerminal(input, output);
    input.end();

    expect(await terminal.ask('> ')).toStrictEqual({ ok: false, error: { type: 'closed' } });
    terminal.close();
  });

  it('can be closed with no question asked', () => {
    const { input, output } = streams();

    expect(() => createReadlineTerminal(input, output).close()).not.toThrow();
  });
});
