import { describe, expect, it } from 'bun:test';
import { switchSetOf } from './command-switches.ts';
import { toggleSwitches } from './command-switch-toggle.ts';

// The numbered list of the terminal: 1 and 2 are mail-drafts, 3 is mail-state, 4 is the To Do group, 5 is planner.
const SET = switchSetOf([
  { name: 'create-mail-draft', category: 'mail', effect: 'draft' },
  { name: 'delete-mail-draft', category: 'mail', effect: 'delete' },
  { name: 'move-mail-message', category: 'mail', effect: 'mail-state' },
  { name: 'create-todo-task', category: 'tasks', effect: 'task-write' },
  { name: 'delete-planner-task', category: 'tasks', effect: 'delete' },
  { name: 'convert-mail-attachment-to-pdf', category: 'mail', effect: 'transient-upload' },
]);

const toggled = (enabled: ReadonlyArray<string>, answer: string): unknown => {
  const result = toggleSwitches(SET, enabled, answer);
  return result.ok ? result.value : result.error;
};

describe('the answer of the user to the numbered list', () => {
  it('turns on the commands of the numbers that are off, with spaces or commas between them', () => {
    expect(toggled([], '4, 1 3')).toStrictEqual(['create-mail-draft', 'move-mail-message', 'create-todo-task']);
  });

  it('turns off a number that is on', () => {
    expect(toggled(['create-mail-draft', 'create-todo-task'], '1')).toStrictEqual(['create-todo-task']);
  });

  it('takes a command name as its number', () => {
    expect(toggled([], 'delete-planner-task')).toStrictEqual(['delete-planner-task']);
  });

  it('turns a full group on when one of its commands is off, and off when all are on', () => {
    expect(toggled(['create-mail-draft'], 'mail-drafts')).toStrictEqual(['create-mail-draft', 'delete-mail-draft']);
    expect(toggled(['create-mail-draft', 'delete-mail-draft', 'create-todo-task'], 'mail-drafts')).toStrictEqual(['create-todo-task']);
  });

  it('turns each command on with `all`, and each one off when all are on', () => {
    const all = SET.switches.map((item) => item.name);

    expect(toggled(['create-todo-task'], 'all')).toStrictEqual(all);
    expect(toggled(all, 'all')).toStrictEqual([]);
  });

  it('applies the items in the order of the answer', () => {
    expect(toggled([], 'mail-drafts 2')).toStrictEqual(['create-mail-draft']);
  });

  it('ignores a name of before that is not in the list', () => {
    expect(toggled(['removed-command'], '1')).toStrictEqual(['create-mail-draft']);
  });

  it('refuses a number that is not in the list, and changes nothing', () => {
    expect(toggled([], '1 6')).toStrictEqual({ type: 'unknown_name', message: '`6` is not a number of the list: the numbers are 1 to 5.' });
    expect(toggled([], '0')).toStrictEqual({ type: 'unknown_name', message: '`0` is not a number of the list: the numbers are 1 to 5.' });
  });

  it('refuses an unknown name with the closest names', () => {
    expect(toggled([], 'plannr')).toMatchObject({ type: 'unknown_name', message: expect.stringContaining('Did you mean `planner`?') });
  });

  it('refuses an answer with no item', () => {
    expect(toggled([], ' , ')).toMatchObject({ type: 'no_name' });
  });
});
