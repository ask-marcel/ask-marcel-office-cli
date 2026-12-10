import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import { createSwitchStoreFake, SWITCH_FILE, switchesOn } from '../test-helpers/switch-store-fake.ts';
import type { SwitchStoreFake } from '../test-helpers/switch-store-fake.ts';
import { createTerminalFake } from '../test-helpers/terminal-fake.ts';
import type { TerminalFake } from '../test-helpers/terminal-fake.ts';
import { buildWriteCli } from './write-program.ts';

/*
 * The `config` command of the write CLI (ADR 0006): it lists the switches, it
 * turns commands on or off with options and no question, and with no option on
 * a terminal it runs the numbered list. On a fake store and a fake terminal.
 */

const captureStdout = async (run: () => Promise<unknown>): Promise<string> => {
  const original = process.stdout.write.bind(process.stdout);
  let captured = '';
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    captured += typeof chunk === 'string' ? chunk : new TextDecoder().decode(chunk);
    return true;
  };
  try {
    await run();
  } finally {
    process.stdout.write = original;
  }
  return captured;
};

type Listing = { readonly file: string; readonly on: number; readonly off: number; readonly saved?: boolean; readonly commands: ReadonlyArray<Record<string, string>> };
type Envelope = { readonly ok: boolean; readonly data?: Listing; readonly error?: string; readonly errorCode?: string };

type Bench = {
  readonly store: SwitchStoreFake;
  readonly failures: () => number;
  readonly run: (...args: string[]) => Promise<string>;
  readonly json: (...args: string[]) => Promise<Envelope>;
};

const bench = (enabled: ReadonlyArray<string> = [], terminal?: TerminalFake): Bench => {
  const store = createSwitchStoreFake(enabled);
  let failures = 0;
  const run = async (...args: string[]): Promise<string> => {
    const program = buildWriteCli({
      graph: fakeWriteGraph(),
      logger: createLoggerFake(),
      fs: createFileSystemFake(),
      switches: switchesOn(store),
      ...(terminal === undefined ? {} : { terminal }),
      version: '1.0.0',
      onCommandError: () => {
        failures += 1;
      },
    });
    return captureStdout(async () => program.parseAsync(['node', 'ask-marcel-office-write', ...args]).catch(() => undefined));
  };
  return { store, failures: () => failures, run, json: async (...args) => JSON.parse(await run('--output', 'json', ...args)) as Envelope };
};

describe('config --list', () => {
  it('prints each command with its group, its effect, its state and the source of the state', async () => {
    const { data } = await bench(['create-mail-draft']).json('config', '--list');

    expect([data?.file, data?.on, data?.off, data?.commands.length]).toStrictEqual([SWITCH_FILE, 1, 47, 48]);
    expect(data?.commands.slice(0, 2)).toStrictEqual([
      { name: 'create-mail-draft', group: 'mail-drafts', effect: 'draft', state: 'on', source: 'file' },
      { name: 'create-reply-draft', group: 'mail-drafts', effect: 'draft', state: 'off', source: 'default' },
    ]);
  });

  it('prints the list as text by default', async () => {
    const out = await bench(['create-mail-draft']).run('config', '--list');

    expect(out).toContain('on: 1');
    expect(out).toContain('name: create-mail-draft');
  });
});

describe('config with a change option', () => {
  it('turns commands and groups on with --enable, saves them and prints the new state', async () => {
    const { store, json } = bench();

    const { data } = await json('config', '--enable', 'calendar,create-mail-draft');

    expect(store.enabled()).toStrictEqual([
      'create-mail-draft',
      'create-calendar-draft',
      'update-calendar-draft',
      'delete-calendar-draft',
      'add-calendar-draft-attachment',
      'remove-calendar-draft-attachment',
    ]);
    expect([data?.on, data?.commands[0]?.['state']]).toStrictEqual([6, 'on']);
  });

  it('turns commands off with --disable, and each one off with --reset', async () => {
    const { store, json } = bench(['create-mail-draft', 'create-todo-task']);

    expect((await json('config', '--disable', 'create-todo-task')).data?.on).toBe(1);
    expect(store.enabled()).toStrictEqual(['create-mail-draft']);
    expect((await json('config', '--reset')).data?.on).toBe(0);
    expect(store.enabled()).toStrictEqual([]);
  });

  it('refuses a name that is not a command, a group or `all`, with exit code 1 and no change', async () => {
    const { store, failures, json } = bench(['create-todo-task']);

    const answer = await json('config', '--enable', 'plannr');

    expect(answer.errorCode).toBe('write_commands_value_invalid');
    expect(answer.error).toContain('enable: `plannr` is not a command with a switch');
    expect([store.enabled(), failures()]).toStrictEqual([['create-todo-task'], 1]);
  });

  it('asks no question on a terminal when an option is given', async () => {
    const terminal = createTerminalFake(['all', 'save']);
    const { store, json } = bench([], terminal);

    await json('config', '--list');
    await json('config', '--enable', 'create-mail-draft');

    expect([terminal.shown.length, store.enabled()]).toStrictEqual([0, ['create-mail-draft']]);
  });
});

describe('config with no option', () => {
  it('prints the list, and never waits, when there is no terminal', async () => {
    const piped = createTerminalFake(['all', 'save'], false);

    expect((await bench(['create-mail-draft']).json('config')).data?.on).toBe(1);
    expect((await bench(['create-mail-draft'], piped).json('config')).data?.on).toBe(1);
    expect(piped.shown).toStrictEqual([]);
  });

  it('runs the numbered list on a terminal, and saves what the person chose', async () => {
    const terminal = createTerminalFake(['1 2', 'save']);
    const { store, json } = bench([], terminal);

    const { data } = await json('config');

    expect(terminal.shown[0]).toContain('   1. [off] create-mail-draft');
    expect(store.enabled()).toStrictEqual(['create-mail-draft', 'create-reply-draft']);
    expect([data?.saved, data?.on]).toStrictEqual([true, 2]);
  });
});
