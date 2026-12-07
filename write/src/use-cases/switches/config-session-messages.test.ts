import { describe, expect, it } from 'bun:test';
import { createSwitchStoreFake } from '../../test-helpers/switch-store-fake.ts';
import { createTerminalFake } from '../../test-helpers/terminal-fake.ts';
import { runConfigSession } from './config-session.ts';
import { WRITE_SWITCH_SET } from './write-switch-set.ts';

/*
 * The end of each screen of the config session (ADR 0006, decision 5): the
 * last command, an empty line, a message only when there is one, then the help.
 */

const HELP = [
  'Type numbers, command names, a group name or `all` to turn items on or off, with spaces or commas between them.',
  'Type `save` to save, or `cancel` to stop with no change.',
  '> ',
];

const screens = async (answers: ReadonlyArray<string>): Promise<ReadonlyArray<ReadonlyArray<string>>> => {
  const terminal = createTerminalFake(answers);
  await runConfigSession({ set: WRITE_SWITCH_SET, store: createSwitchStoreFake(), binName: 'ask-marcel-office-write' }, terminal);
  return terminal.shown.map((screen) => screen.split('\n'));
};

describe('the end of a screen of the config session', () => {
  it('has no message on the first screen when the file can be read', async () => {
    const [first] = await screens(['cancel']);

    expect(first?.slice(-5)).toStrictEqual(['  46. [off] remove-calendar-draft-attachment', '', ...HELP]);
  });

  it('has no message after a good answer', async () => {
    const [, second] = await screens(['46', 'cancel']);

    expect(second?.slice(-5)).toStrictEqual(['  46. [on ] remove-calendar-draft-attachment', '', ...HELP]);
  });

  it('has the reason on its own line after a bad answer, and no message on the screen after that', async () => {
    const [, second, third] = await screens(['99', '1', 'cancel']);

    expect(second?.slice(-6)).toStrictEqual(['  46. [off] remove-calendar-draft-attachment', '', '`99` is not a number of the list: the numbers are 1 to 46.', ...HELP]);
    expect(third?.slice(-5)).toStrictEqual(['  46. [off] remove-calendar-draft-attachment', '', ...HELP]);
  });
});
