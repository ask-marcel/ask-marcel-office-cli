import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { WorkNotes } from '@ask-marcel/office-core/use-cases/commands/work-notes.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import { createSeededTodoStore } from '../test-helpers/todo-store-fake.ts';
import { gatedCommandsFor } from './write-library-commands.ts';

/*
 * The plan of a command in the library (ADR 0006, decision 2): a plan makes no
 * write, so it passes for a command that is off, as `--dry-run` does on the
 * CLI. The write of the plan (`apply`) is behind the gate.
 */

const FILE = join('/home/u', '.ask-marcel', 'write-commands.json');
const ON = '{"version":1,"enabled":["create-mail-draft"]}';
const PARAMS = { subject: 'Agenda', bodyContent: 'Hi.', toRecipients: 'kim.lee@contoso.com' };

const bench = (
  file?: string
): {
  readonly mailbox: ReturnType<typeof createMailboxFake>;
  readonly disk: ReturnType<typeof createFileSystemFake>;
  readonly plan: () => ReturnType<NonNullable<ReturnType<typeof gatedCommandsFor>[string]['plan']>>;
} => {
  const disk = createFileSystemFake();
  if (file !== undefined) disk.seed(FILE, file);
  const mailbox = createMailboxFake();
  const command = gatedCommandsFor({ home: '/home/u', env: {}, disk })['create-mail-draft'];
  if (command?.plan === undefined) throw new Error('create-mail-draft has no plan');
  const { plan } = command;
  return { mailbox, disk, plan: async () => plan(mailbox.graph, PARAMS) };
};

describe('the plan of a library command that is off', () => {
  it('passes and shows the changes, because a plan makes no write', async () => {
    const { mailbox, plan } = bench();

    const planned = await plan();

    expect(planned.ok ? planned.value.changes : planned.error).toStrictEqual([{ action: 'create-draft', target: '/me/messages', before: {} }]);
    expect(mailbox.messages.size).toBe(0);
  });

  it('refuses the write of the plan, and makes no Graph call for it', async () => {
    const { mailbox, plan } = bench();
    const planned = await plan();
    const callsOfThePlan = mailbox.calls.length;

    const applied = planned.ok ? await planned.value.apply() : planned;

    expect(applied.ok ? undefined : applied.error).toMatchObject({ type: 'validation_error', code: 'write_command_off' });
    expect([mailbox.messages.size, mailbox.calls.length]).toStrictEqual([0, callsOfThePlan]);
  });

  it('makes the write after the file turns the command on, with the same plan', async () => {
    const { mailbox, disk, plan } = bench();
    const planned = await plan();
    disk.seed(FILE, ON);

    const applied = planned.ok ? await planned.value.apply() : planned;

    expect([applied.ok, mailbox.messages.size]).toStrictEqual([true, 1]);
  });
});

describe('the plan of a library command that is on', () => {
  it('passes, and its write makes the draft', async () => {
    const { mailbox, plan } = bench(ON);
    const planned = await plan();

    const applied = planned.ok ? await planned.value.apply() : planned;

    expect([applied.ok, mailbox.messages.size]).toStrictEqual([true, 1]);
  });
});

describe('the plan of a library command that is on', () => {
  it('gives the notes of the program to its write, so that a move that was stopped makes no second copy', async () => {
    const disk = createFileSystemFake();
    disk.seed(FILE, '{"version":1,"enabled":["move-todo-task"]}');
    const planned = await gatedCommandsFor({ home: '/home/u', env: {}, disk })['move-todo-task']?.plan?.(createSeededTodoStore().graph, {
      list: 'Tasks',
      taskId: 'task-a',
      to: 'Later',
    });
    const keys: string[] = [];
    const notes: WorkNotes = async (key) => {
      keys.push(key);
      return err({ type: 'validation_error', message: 'stopped' });
    };
    const applied = planned?.ok === true ? await planned.value.apply(notes) : planned;
    expect(keys).toEqual(['move-todo-task task-a']);
    expect(JSON.stringify(applied)).toContain('stopped');
  });
});
