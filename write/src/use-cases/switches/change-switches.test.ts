import { describe, expect, it } from 'bun:test';
import { createSwitchStoreFake, SWITCH_FILE } from '../../test-helpers/switch-store-fake.ts';
import type { SwitchStoreFake } from '../../test-helpers/switch-store-fake.ts';
import { changeSwitches, listSwitches } from './change-switches.ts';
import type { SwitchChange, SwitchListing } from './change-switches.ts';
import { WRITE_SWITCH_SET } from './write-switch-set.ts';

/*
 * What `config` does (ADR 0006), on the real switch set and a fake store: it
 * lists the state of each command with a switch, and it turns commands on or
 * off in the file of the user.
 */

const depsOn = (store: SwitchStoreFake, environment?: string): Parameters<typeof listSwitches>[0] => ({
  set: WRITE_SWITCH_SET,
  store,
  binName: 'ask-marcel-office-write',
  ...(environment === undefined ? {} : { environment }),
});

const listed = async (store: SwitchStoreFake, environment?: string): Promise<SwitchListing> => {
  const result = await listSwitches(depsOn(store, environment));
  if (!result.ok) throw new Error(result.error.message);
  return result.value;
};

const changed = async (store: SwitchStoreFake, change: SwitchChange, environment?: string): Promise<SwitchListing> => {
  const result = await changeSwitches(depsOn(store, environment), change);
  if (!result.ok) throw new Error(result.error.message);
  return result.value;
};

const onNames = (listing: SwitchListing): ReadonlyArray<string> => listing.commands.filter((item) => item.state === 'on').map((item) => item.name);

describe('the list of the switches', () => {
  it('shows each of the 48 commands off, with its group and its effect, when the user chose nothing', async () => {
    const listing = await listed(createSwitchStoreFake());

    expect([listing.file, listing.on, listing.off, listing.commands.length]).toStrictEqual([SWITCH_FILE, 0, 48, 48]);
    expect(listing.commands[0]).toStrictEqual({ name: 'create-mail-draft', group: 'mail-drafts', effect: 'draft', state: 'off', source: 'default' });
    expect(listing.warning).toBeUndefined();
  });

  it('says where each state comes from: the file, the variable or the default', async () => {
    const listing = await listed(createSwitchStoreFake(['create-mail-draft']), 'calendar');

    expect([listing.on, listing.off]).toStrictEqual([6, 42]);
    expect(listing.commands.filter((item) => item.state === 'on').map((item) => [item.name, item.source])).toStrictEqual([
      ['create-mail-draft', 'file'],
      ['create-calendar-draft', 'environment'],
      ['update-calendar-draft', 'environment'],
      ['delete-calendar-draft', 'environment'],
      ['add-calendar-draft-attachment', 'environment'],
      ['remove-calendar-draft-attachment', 'environment'],
    ]);
  });

  it('warns, and shows each command off, when the file cannot be read', async () => {
    const listing = await listed(createSwitchStoreFake(['create-mail-draft'], { unreadable: `${SWITCH_FILE} is not JSON: Unexpected end` }));

    expect(listing.on).toBe(0);
    expect(listing.warning).toBe(
      `The file of the switches turns no command on, because it cannot be read: ${SWITCH_FILE} is not JSON: Unexpected end. \`ask-marcel-office-write config --enable <names>\` writes it again.`
    );
  });

  it('is an error when the variable has a bad value', async () => {
    const result = await listSwitches(depsOn(createSwitchStoreFake(), 'nope'));

    expect(result.ok ? undefined : result.error.code).toBe('write_commands_value_invalid');
  });
});

describe('a change of the switches', () => {
  it('turns on command names and groups, saves them in the order of the list, and shows the new state', async () => {
    const store = createSwitchStoreFake(['create-todo-task']);

    const listing = await changed(store, { enable: 'calendar,create-mail-draft' });

    expect(store.enabled()).toStrictEqual([
      'create-mail-draft',
      'create-todo-task',
      'create-calendar-draft',
      'update-calendar-draft',
      'delete-calendar-draft',
      'add-calendar-draft-attachment',
      'remove-calendar-draft-attachment',
    ]);
    expect(onNames(listing)).toStrictEqual(store.enabled());
    expect(listing.commands.find((item) => item.name === 'create-mail-draft')?.source).toBe('file');
  });

  it('turns commands off', async () => {
    const store = createSwitchStoreFake(['create-mail-draft', 'create-todo-task', 'update-todo-task']);

    const listing = await changed(store, { disable: 'todo' });

    expect(store.enabled()).toStrictEqual(['create-mail-draft']);
    expect([listing.on, listing.off]).toStrictEqual([1, 47]);
  });

  it('turns on first and off second when one change does both', async () => {
    const store = createSwitchStoreFake();

    await changed(store, { enable: 'mail-state', disable: 'create-mail-folder' });

    expect(store.enabled()).toStrictEqual(['move-mail-message', 'move-mail-thread', 'mark-mail-message', 'set-mail-flag', 'set-mail-categories']);
  });

  it('turns each command off on a reset, and then on the names of the same change', async () => {
    const store = createSwitchStoreFake(['create-mail-draft', 'create-todo-task']);

    expect((await changed(store, { reset: true })).on).toBe(0);
    expect(store.enabled()).toStrictEqual([]);
    await changed(store, { enable: 'create-mail-draft' });
    expect((await changed(store, { reset: true, enable: 'create-todo-task' })).on).toBe(1);
    expect(store.enabled()).toStrictEqual(['create-todo-task']);
  });

  it('keeps a name of the file that is not a command of this version, except on a reset', async () => {
    const store = createSwitchStoreFake(['command-of-a-later-version', 'create-todo-task']);

    await changed(store, { enable: 'create-mail-draft' });
    expect(store.enabled()).toStrictEqual(['create-mail-draft', 'create-todo-task', 'command-of-a-later-version']);

    await changed(store, { reset: true });
    expect(store.enabled()).toStrictEqual([]);
  });

  it('shows a command that the variable keeps on after the file turns it off', async () => {
    const store = createSwitchStoreFake(['create-mail-draft']);

    const listing = await changed(store, { disable: 'create-mail-draft' }, 'create-mail-draft');

    expect(store.enabled()).toStrictEqual([]);
    expect(listing.commands[0]).toMatchObject({ name: 'create-mail-draft', state: 'on', source: 'environment' });
  });

  it('refuses a bad name, says which option holds it, and changes nothing', async () => {
    const store = createSwitchStoreFake(['create-todo-task']);

    const enable = await changeSwitches(depsOn(store), { enable: 'create-mail-draft,plannr' });
    const disable = await changeSwitches(depsOn(store), { disable: 'convert-mail-attachment-to-pdf' });

    expect(enable.ok ? undefined : enable.error).toMatchObject({
      code: 'write_commands_value_invalid',
      source: 'validation',
      message: expect.stringMatching(/^enable: `plannr` is not a command/),
    });
    expect(disable.ok ? undefined : disable.error.message).toBe('disable: `convert-mail-attachment-to-pdf` is always on: it leaves nothing in Microsoft 365, so it has no switch.');
    expect(store.enabled()).toStrictEqual(['create-todo-task']);
  });

  it('writes a file that could not be read again from an empty list, and says so', async () => {
    const store = createSwitchStoreFake(['create-todo-task'], { unreadable: 'broken' });

    const listing = await changed(store, { enable: 'create-mail-draft' });

    expect(store.enabled()).toStrictEqual(['create-mail-draft']);
    expect(listing.warning).toBe('The file of the switches could not be read (broken). It now holds only the commands of this change.');
  });

  it('is an error when the file cannot be written', async () => {
    const result = await changeSwitches(depsOn(createSwitchStoreFake([], { failSaves: `${SWITCH_FILE} cannot be written: ENOSPC` })), { enable: 'all' });

    expect(result.ok ? undefined : result.error).toStrictEqual({ code: 'switch_file_failed', source: 'cli', message: `${SWITCH_FILE} cannot be written: ENOSPC` });
  });
});
