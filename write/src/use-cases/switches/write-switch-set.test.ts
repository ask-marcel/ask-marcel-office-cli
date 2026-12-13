import { describe, expect, it } from 'bun:test';
import { SWITCH_GROUPS } from '../../domain/command-switches.ts';
import { commands } from '../commands/write-commands.ts';
import { WRITE_SWITCH_SET } from './write-switch-set.ts';

const namesOf = (group: string): ReadonlyArray<string> => WRITE_SWITCH_SET.switches.filter((item) => item.group === group).map((item) => item.name);

describe('the switches of the write registry', () => {
  it('gives a switch to each of the 51 commands that change the tenant, and none to the 3 PDF conversions', () => {
    expect(WRITE_SWITCH_SET.switches).toHaveLength(51);
    expect(WRITE_SWITCH_SET.alwaysOn).toStrictEqual(['convert-mail-attachment-to-pdf', 'convert-calendar-event-attachment-to-pdf', 'convert-group-post-attachment-to-pdf']);
    expect([...WRITE_SWITCH_SET.switches.map((item) => item.name), ...WRITE_SWITCH_SET.alwaysOn].toSorted((a, b) => a.localeCompare(b))).toStrictEqual(
      Object.keys(commands).toSorted((a, b) => a.localeCompare(b))
    );
  });

  it('puts the mail commands in mail-drafts and mail-state, and the calendar drafts in calendar', () => {
    expect(namesOf('mail-drafts')).toStrictEqual([
      'create-mail-draft',
      'create-reply-draft',
      'create-forward-draft',
      'update-mail-draft',
      'delete-mail-draft',
      'add-mail-draft-attachment',
      'remove-mail-draft-attachment',
    ]);
    expect(namesOf('mail-state')).toStrictEqual(['move-mail-message', 'move-mail-thread', 'mark-mail-message', 'set-mail-flag', 'set-mail-categories', 'create-mail-folder']);
    expect(namesOf('calendar')).toStrictEqual([
      'create-calendar-draft',
      'update-calendar-draft',
      'delete-calendar-draft',
      'add-calendar-draft-attachment',
      'remove-calendar-draft-attachment',
    ]);
  });

  it('puts the 14 To Do commands in todo and the 14 Planner commands in planner', () => {
    expect(namesOf('todo')).toHaveLength(14);
    expect(namesOf('todo').every((name) => name.includes('todo'))).toBe(true);
    expect(namesOf('planner')).toHaveLength(14);
    expect(namesOf('planner').every((name) => name.includes('planner'))).toBe(true);
  });

  // The group rule knows these categories only: a write command of another category needs a group first.
  it('holds only commands of the categories that the group rule knows', () => {
    const categories = new Set(WRITE_SWITCH_SET.switches.map((item) => commands[item.name]?.meta.category));

    expect([...categories].toSorted((a, b) => a.localeCompare(b))).toStrictEqual(['calendar', 'drive', 'mail', 'tasks']);
    expect(SWITCH_GROUPS).toHaveLength(6);
    expect(namesOf('drive')).toStrictEqual(['upload-drive-file', 'create-drive-folder', 'rename-drive-item', 'move-drive-item', 'copy-drive-item']);
  });
});
