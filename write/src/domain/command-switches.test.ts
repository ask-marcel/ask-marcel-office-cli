import { describe, expect, it } from 'bun:test';
import { parseSwitchValues, switchSetOf, switchStates } from './command-switches.ts';

// A small registry: one command for each group, one PDF conversion and one read.
const FACTS = [
  { name: 'create-mail-draft', category: 'mail', effect: 'draft' },
  { name: 'delete-mail-draft', category: 'mail', effect: 'delete' },
  { name: 'convert-mail-attachment-to-pdf', category: 'mail', effect: 'transient-upload' },
  { name: 'move-mail-message', category: 'mail', effect: 'mail-state' },
  { name: 'create-todo-task', category: 'tasks', effect: 'task-write' },
  { name: 'delete-planner-task', category: 'tasks', effect: 'delete' },
  { name: 'create-calendar-draft', category: 'calendar', effect: 'calendar-draft' },
  { name: 'list-mail-messages', category: 'mail', effect: 'read' },
];

const SET = switchSetOf(FACTS);

const parsed = (raw: string): unknown => {
  const result = parseSwitchValues(raw, SET);
  return result.ok ? result.value : result.error;
};

describe('the switches of a registry', () => {
  it('gives each command that changes the tenant one group, in the order of the groups', () => {
    expect(SET.switches).toStrictEqual([
      { name: 'create-mail-draft', group: 'mail-drafts', effect: 'draft' },
      { name: 'delete-mail-draft', group: 'mail-drafts', effect: 'delete' },
      { name: 'move-mail-message', group: 'mail-state', effect: 'mail-state' },
      { name: 'create-todo-task', group: 'todo', effect: 'task-write' },
      { name: 'delete-planner-task', group: 'planner', effect: 'delete' },
      { name: 'create-calendar-draft', group: 'calendar', effect: 'calendar-draft' },
    ]);
  });

  it('keeps a PDF conversion always on, and gives a read command no switch', () => {
    expect(SET.alwaysOn).toStrictEqual(['convert-mail-attachment-to-pdf']);
  });
});

describe('the parse of an enable or disable value', () => {
  it('takes command names with commas and spaces, one time each, in the order of the groups', () => {
    expect(parsed(' create-todo-task , create-mail-draft,create-todo-task')).toStrictEqual(['create-mail-draft', 'create-todo-task']);
  });

  it('takes a group name as each command of the group', () => {
    expect(parsed('mail-drafts,create-calendar-draft')).toStrictEqual(['create-mail-draft', 'delete-mail-draft', 'create-calendar-draft']);
  });

  it('takes `all` as each command that has a switch', () => {
    expect(parsed('all')).toStrictEqual(SET.switches.map((item) => item.name));
  });

  it('refuses an unknown name with the closest names', () => {
    expect(parsed('create-mail-draft,create-mail-drafts')).toStrictEqual({
      type: 'unknown_name',
      message:
        '`create-mail-drafts` is not a command with a switch, not a group and not `all`. Did you mean `create-mail-draft`? The groups are mail-drafts, mail-state, todo, planner, calendar and drive.',
    });
  });

  it('refuses a misspelled group with the closest group', () => {
    expect(parsed('plannr')).toStrictEqual({
      type: 'unknown_name',
      message:
        '`plannr` is not a command with a switch, not a group and not `all`. Did you mean `planner`? The groups are mail-drafts, mail-state, todo, planner, calendar and drive.',
    });
  });

  it('gives no suggestion when no name is close', () => {
    expect(parsed('xyz')).toStrictEqual({
      type: 'unknown_name',
      message: '`xyz` is not a command with a switch, not a group and not `all`. The groups are mail-drafts, mail-state, todo, planner, calendar and drive.',
    });
  });

  it('says that a PDF conversion is always on and has no switch', () => {
    expect(parsed('convert-mail-attachment-to-pdf')).toStrictEqual({
      type: 'always_on',
      message: '`convert-mail-attachment-to-pdf` is always on: it leaves nothing in Microsoft 365, so it has no switch.',
    });
  });

  it('refuses a value with no name', () => {
    expect(parsed(' , ')).toStrictEqual({ type: 'no_name', message: 'Give one name or more: command names, group names or `all`, with a comma between them.' });
  });
});

describe('the state of each command', () => {
  it('is off by default, on from the file, and on from the environment when the file does not have it', () => {
    const states = switchStates(SET, ['create-mail-draft', 'create-todo-task'], ['create-todo-task', 'delete-planner-task']);

    expect(states.map((item) => [item.name, item.state, item.source])).toStrictEqual([
      ['create-mail-draft', 'on', 'file'],
      ['delete-mail-draft', 'off', 'default'],
      ['move-mail-message', 'off', 'default'],
      ['create-todo-task', 'on', 'file'],
      ['delete-planner-task', 'on', 'environment'],
      ['create-calendar-draft', 'off', 'default'],
    ]);
  });

  it('keeps the group and the effect of each command, and ignores a name that is not a command', () => {
    expect(switchStates(SET, ['removed-command'], []).slice(0, 1)).toStrictEqual([
      { name: 'create-mail-draft', group: 'mail-drafts', effect: 'draft', state: 'off', source: 'default' },
    ]);
  });
});
