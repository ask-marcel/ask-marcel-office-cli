import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import type { MailboxFake } from '../test-helpers/mailbox-fake.ts';
import { commands } from '../use-cases/commands/write-commands.ts';
import { createWriteCommands, gatedCommandsFor } from './write-library-commands.ts';

/*
 * The registry that the library entry gives (ADR 0006): each command is behind
 * the gate, so a program that uses the library runs a command that changes the
 * tenant only when the file, the variable or its own option turns it on.
 */

const FILE = join('/home/u', '.ask-marcel', 'write-commands.json');

type Bench = { readonly mailbox: MailboxFake; readonly registry: ReturnType<typeof gatedCommandsFor> };

const bench = (options: { readonly file?: string; readonly env?: Readonly<Record<string, string>>; readonly enabledInCode?: string } = {}): Bench => {
  const disk = createFileSystemFake();
  if (options.file !== undefined) disk.seed(FILE, options.file);
  const registry = gatedCommandsFor({ home: '/home/u', env: options.env ?? {}, disk, ...(options.enabledInCode === undefined ? {} : { enabledInCode: options.enabledInCode }) });
  return { mailbox: createMailboxFake(), registry };
};

const PARAMS = { subject: 'Agenda', bodyContent: 'Hi.', toRecipients: 'kim.lee@contoso.com' };

const errorOf = (result: { readonly ok: boolean; readonly error?: unknown }): unknown => (result.ok ? undefined : result.error);

describe('the commands of the write library', () => {
  it('are the 47 commands of the write registry, each with its own meta and schema', () => {
    const { registry } = bench();

    expect(Object.keys(registry)).toStrictEqual(Object.keys(commands));
    expect(registry['create-mail-draft']?.meta).toBe(commands['create-mail-draft']?.meta as never);
    expect(registry['create-mail-draft']?.schema).toBe(commands['create-mail-draft']?.schema as never);
  });

  it('refuse to execute a command that is off, before any Graph call, and name the option of the program', async () => {
    const { mailbox, registry } = bench();

    const result = await registry['create-mail-draft']?.execute(mailbox.graph, PARAMS);

    expect(errorOf(result ?? { ok: true })).toMatchObject({ type: 'validation_error', code: 'write_command_off' });
    expect((errorOf(result ?? { ok: true }) as { readonly message: string }).message).toContain(
      "or make the registry with `createWriteCommands({ enable: 'create-mail-draft' })`."
    );
    expect(mailbox.calls).toEqual([]);
  });

  it('refuse the plan of a command that is off, before any Graph call', async () => {
    const { mailbox, registry } = bench();

    const planned = await registry['update-mail-draft']?.plan?.(mailbox.graph, { messageId: 'draft-1', subject: 'New' });

    expect(errorOf(planned ?? { ok: true })).toMatchObject({ type: 'validation_error', code: 'write_command_off' });
    expect(mailbox.calls).toEqual([]);
  });

  it('execute and plan a command that the file turns on', async () => {
    const { mailbox, registry } = bench({ file: '{"version":1,"enabled":["create-mail-draft"]}' });

    expect((await registry['create-mail-draft']?.execute(mailbox.graph, PARAMS))?.ok).toBe(true);
    expect((await registry['create-mail-draft']?.plan?.(mailbox.graph, PARAMS))?.ok).toBe(true);
    expect(mailbox.messages.size).toBe(1);
  });

  it('execute a command that the variable or the program turns on', async () => {
    const byVariable = bench({ env: { ASKMARCEL_WRITE_COMMANDS: 'mail-drafts' } });
    const byProgram = bench({ enabledInCode: 'create-mail-draft' });

    expect((await byVariable.registry['create-mail-draft']?.execute(byVariable.mailbox.graph, PARAMS))?.ok).toBe(true);
    expect((await byProgram.registry['create-mail-draft']?.execute(byProgram.mailbox.graph, PARAMS))?.ok).toBe(true);
  });

  it('keep a command with no plan with no plan', () => {
    expect(bench().registry['convert-mail-attachment-to-pdf']?.plan).toBeUndefined();
  });
});

describe('createWriteCommands', () => {
  it('gives the 47 commands, and takes the names to turn on as text or as a list', async () => {
    const registry = createWriteCommands({ enable: ['mail-drafts', 'nope'] });

    expect(Object.keys(registry)).toHaveLength(47);
    // A bad name is an error before the read of any file.
    expect(errorOf(await (registry['create-mail-draft']?.execute(createMailboxFake().graph, PARAMS) ?? Promise.resolve({ ok: true })))).toMatchObject({
      code: 'write_commands_value_invalid',
      message: expect.stringContaining('createWriteCommands({ enable }): `nope` is not a command with a switch'),
    });
    expect(
      errorOf(await (createWriteCommands({ enable: 'nope' })['create-mail-draft']?.execute(createMailboxFake().graph, PARAMS) ?? Promise.resolve({ ok: true })))
    ).toMatchObject({
      code: 'write_commands_value_invalid',
    });
  });

  it('with no option makes the registry with no name of the program', () => {
    expect(Object.keys(createWriteCommands())).toHaveLength(47);
  });
});
