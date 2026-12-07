import { describe, expect, it } from 'bun:test';
import { createSwitchStoreFake } from '../../test-helpers/switch-store-fake.ts';
import { readSwitches } from './read-switches.ts';
import { WRITE_SWITCH_SET } from './write-switch-set.ts';

/*
 * What the report of the switches holds beside the states (ADR 0006): the
 * names of the file as they are, and the names that the process turns on.
 */

const report = async (options: { readonly environment?: string; readonly enabledInCode?: string }): Promise<{ readonly fileNames: unknown; readonly processNames: unknown }> => {
  const store = createSwitchStoreFake(['create-mail-draft', 'command-of-a-later-version']);
  const result = await readSwitches({ set: WRITE_SWITCH_SET, store, binName: 'ask-marcel-office-write', ...options });
  if (!result.ok) throw new Error(result.error.message);
  return { fileNames: result.value.fileNames, processNames: result.value.processNames };
};

describe('the report of the switches', () => {
  it('holds the names of the file as they are, and no name of the process when the variable is not set', async () => {
    expect(await report({})).toStrictEqual({ fileNames: ['create-mail-draft', 'command-of-a-later-version'], processNames: [] });
  });

  it('holds no name of the process when the variable has no text', async () => {
    expect((await report({ environment: '  ' })).processNames).toStrictEqual([]);
  });

  it('holds the commands of the variable, then those of the program', async () => {
    const { processNames } = await report({ environment: 'calendar', enabledInCode: 'create-todo-task' });

    expect(processNames).toStrictEqual([
      'create-calendar-draft',
      'update-calendar-draft',
      'delete-calendar-draft',
      'add-calendar-draft-attachment',
      'remove-calendar-draft-attachment',
      'create-todo-task',
    ]);
  });
});
