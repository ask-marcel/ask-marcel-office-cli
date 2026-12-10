import { describe, expect, it } from 'bun:test';
import { createSwitchStoreFake, SWITCH_FILE } from '../../test-helpers/switch-store-fake.ts';
import type { SwitchStoreFake } from '../../test-helpers/switch-store-fake.ts';
import { createTerminalFake } from '../../test-helpers/terminal-fake.ts';
import type { TerminalFake } from '../../test-helpers/terminal-fake.ts';
import { runConfigSession } from './config-session.ts';
import { WRITE_SWITCH_SET } from './write-switch-set.ts';

/*
 * `config` with no option on a terminal (ADR 0006, decision 5): a numbered list
 * of the commands by group, the person types items to turn on or off, then
 * `save` or `cancel`. On the real switch set, a fake store and a fake terminal.
 */

type Session = { readonly store: SwitchStoreFake; readonly terminal: TerminalFake; readonly saved: boolean | string; readonly on: number };

const session = async (answers: ReadonlyArray<string>, store: SwitchStoreFake = createSwitchStoreFake(), environment?: string): Promise<Session> => {
  const terminal = createTerminalFake(answers);
  const deps = { set: WRITE_SWITCH_SET, store, binName: 'ask-marcel-office-write', ...(environment === undefined ? {} : { environment }) };
  const result = await runConfigSession(deps, terminal);
  return { store, terminal, saved: result.ok ? result.value.saved : result.error.code, on: result.ok ? result.value.on : -1 };
};

const linesOf = (screen: string | undefined): ReadonlyArray<string> => (screen ?? '').split('\n');

describe('the config session on a terminal', () => {
  it('shows the file, then each command with a number and its state, under the name of its group', async () => {
    const { terminal } = await session(['cancel'], createSwitchStoreFake(['create-reply-draft']));
    const lines = linesOf(terminal.shown[0]);

    expect(lines.slice(0, 5)).toStrictEqual([
      `Write commands that change Microsoft 365. The choice is in ${SWITCH_FILE}`,
      '',
      'mail-drafts',
      '   1. [off] create-mail-draft',
      '   2. [on ] create-reply-draft',
    ]);
    expect(lines).toContain('mail-state');
    expect(lines).toContain('  14. [off] create-todo-task');
    expect(lines).toContain('  46. [off] remove-calendar-draft-attachment');
    expect(lines.slice(-3)).toStrictEqual([
      'Type numbers, command names, a group name or `all` to turn items on or off, with spaces or commas between them.',
      'Type `save` to save, or `cancel` to stop with no change.',
      '> ',
    ]);
  });

  it('turns the typed items on or off, shows the new list, and saves on `save`', async () => {
    const { store, terminal, saved, on } = await session(['1 14', 'calendar', '14', 'save']);

    expect(linesOf(terminal.shown[1])).toContain('   1. [on ] create-mail-draft');
    expect(linesOf(terminal.shown[3])).toContain('  14. [off] create-todo-task');
    expect(store.enabled()).toStrictEqual([
      'create-mail-draft',
      'create-calendar-draft',
      'update-calendar-draft',
      'delete-calendar-draft',
      'add-calendar-draft-attachment',
      'remove-calendar-draft-attachment',
    ]);
    expect([saved, on, terminal.closes()]).toStrictEqual([true, 6, 1]);
  });

  it('changes nothing on `cancel`', async () => {
    const { store, saved, on, terminal } = await session(['all', 'cancel'], createSwitchStoreFake(['create-mail-draft']));

    expect(store.enabled()).toStrictEqual(['create-mail-draft']);
    expect([saved, on, terminal.closes()]).toStrictEqual([false, 1, 1]);
  });

  it('changes nothing when the input closes before `save`', async () => {
    const { store, saved } = await session(['all']);

    expect([store.enabled(), saved]).toStrictEqual([[], false]);
  });

  it('shows why an item is refused, keeps the list as it was, and asks again', async () => {
    const { terminal, store } = await session(['1 99', '', 'save']);
    const second = linesOf(terminal.shown[1]);

    expect(second).toContain('   1. [off] create-mail-draft');
    expect(second.at(-4)).toBe('`99` is not a number of the list: the numbers are 1 to 48.');
    expect(linesOf(terminal.shown[2]).at(-4)).toBe('');
    expect(store.enabled()).toStrictEqual([]);
  });

  it('takes `save` and `cancel` with capital letters and spaces around them', async () => {
    expect((await session(['1', '  SAVE '])).saved).toBe(true);
    expect((await session(['1', ' Cancel'])).saved).toBe(false);
  });

  it('marks a command that the variable turns on for this process, and does not put it in the file', async () => {
    const { terminal, store } = await session(['2', 'save'], createSwitchStoreFake(), 'create-mail-draft');

    expect(linesOf(terminal.shown[0])).toContain('   1. [off] create-mail-draft   (on in this process: ASKMARCEL_WRITE_COMMANDS)');
    expect(store.enabled()).toStrictEqual(['create-reply-draft']);
  });

  it('keeps a name of the file that is not a command of this version', async () => {
    const { store } = await session(['1', 'save'], createSwitchStoreFake(['command-of-a-later-version']));

    expect(store.enabled()).toStrictEqual(['create-mail-draft', 'command-of-a-later-version']);
  });

  it('says that the file cannot be read, shows each command off, and writes the file again on `save`', async () => {
    const { terminal, store, saved } = await session(['1', 'save'], createSwitchStoreFake(['create-todo-task'], { unreadable: 'broken' }));

    expect(linesOf(terminal.shown[0]).at(-4)).toBe('The file cannot be read (broken), so each command is off. `save` writes the file again.');
    expect(linesOf(terminal.shown[0])).toContain('  14. [off] create-todo-task');
    expect([store.enabled(), saved]).toStrictEqual([['create-mail-draft'], true]);
  });

  it('is an error, with no question, when the variable has a bad value', async () => {
    const { saved, terminal } = await session(['save'], createSwitchStoreFake(), 'nope');

    expect([saved, terminal.shown.length, terminal.closes()]).toStrictEqual(['write_commands_value_invalid', 0, 1]);
  });
});
