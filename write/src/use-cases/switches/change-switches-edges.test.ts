import { describe, expect, it } from 'bun:test';
import { createSwitchStoreFake } from '../../test-helpers/switch-store-fake.ts';
import type { SwitchStoreFake } from '../../test-helpers/switch-store-fake.ts';
import { changeSwitches, listSwitches, replaceSwitches } from './change-switches.ts';
import { WRITE_SWITCH_SET } from './write-switch-set.ts';

/*
 * The edges of the list and of the change of the switches (ADR 0006): an answer
 * has a warning only when there is one, a bad variable stops each change before
 * the file is written, and the result of the terminal list replaces the
 * commands of this version only.
 */

const depsOn = (store: SwitchStoreFake, environment?: string): Parameters<typeof listSwitches>[0] => ({
  set: WRITE_SWITCH_SET,
  store,
  binName: 'ask-marcel-office-write',
  ...(environment === undefined ? {} : { environment }),
});

const keysOf = (result: { readonly ok: boolean; readonly value?: object }): ReadonlyArray<string> => Object.keys(result.value ?? {});

describe('an answer with no warning', () => {
  it('has no warning field after a list, a change and a replacement of a file that can be read', async () => {
    const store = createSwitchStoreFake(['create-mail-draft']);
    const fields = ['file', 'on', 'off', 'commands'];

    expect(keysOf(await listSwitches(depsOn(store)))).toStrictEqual(fields);
    expect(keysOf(await changeSwitches(depsOn(store), { enable: 'create-todo-task' }))).toStrictEqual(fields);
    expect(keysOf(await replaceSwitches(depsOn(store), ['create-mail-draft']))).toStrictEqual(fields);
  });
});

describe('a bad value of the variable', () => {
  it('stops a change with its error, and the file stays as it was', async () => {
    const store = createSwitchStoreFake(['create-mail-draft']);

    const result = await changeSwitches(depsOn(store, 'nope'), { enable: 'create-todo-task' });

    expect(result.ok ? undefined : result.error.code).toBe('write_commands_value_invalid');
    expect(store.enabled()).toStrictEqual(['create-mail-draft']);
  });

  it('stops a replacement with its error, and the file stays as it was', async () => {
    const store = createSwitchStoreFake(['create-mail-draft']);

    const result = await replaceSwitches(depsOn(store, 'nope'), ['create-todo-task']);

    expect(result.ok ? undefined : result.error.code).toBe('write_commands_value_invalid');
    expect(store.enabled()).toStrictEqual(['create-mail-draft']);
  });
});

describe('the replacement of the commands that are on', () => {
  it('turns off a command of this version that the new list does not hold, and keeps a name of a later version one time', async () => {
    const store = createSwitchStoreFake(['create-mail-draft', 'command-of-a-later-version']);

    const result = await replaceSwitches(depsOn(store), ['create-todo-task']);

    expect(store.enabled()).toStrictEqual(['create-todo-task', 'command-of-a-later-version']);
    expect(result.ok ? result.value.on : -1).toBe(1);
  });
});

describe('a change with one option only', () => {
  it('writes only command names: an option that is not given adds no name', async () => {
    const enableOnly = createSwitchStoreFake(['create-todo-task']);
    const disableOnly = createSwitchStoreFake(['create-mail-draft', 'create-todo-task']);

    await changeSwitches(depsOn(enableOnly), { enable: 'create-mail-draft' });
    await changeSwitches(depsOn(disableOnly), { disable: 'create-todo-task' });

    expect(enableOnly.enabled()).toStrictEqual(['create-mail-draft', 'create-todo-task']);
    expect(disableOnly.enabled()).toStrictEqual(['create-mail-draft']);
  });
});
