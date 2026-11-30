import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import type { MailboxFake } from '../test-helpers/mailbox-fake.ts';
import { recorderOf } from '../test-helpers/run-write.ts';
import { createSwitchStoreFake, switchesOn } from '../test-helpers/switch-store-fake.ts';
import { buildWriteCli } from './write-program.ts';

/*
 * The gate on the write CLI (ADR 0006), with a fake mailbox and a fake store of
 * the switches: a command that changes the tenant is refused until it is on,
 * before any Graph call. Its dry-run, the undo, the PDF conversions and the
 * docs are never refused.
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

type Envelope = { readonly ok: boolean; readonly data?: Record<string, unknown>; readonly error?: string; readonly errorCode?: string };

type Bench = { readonly mailbox: MailboxFake; readonly failures: () => number; readonly cli: (...args: string[]) => Promise<Envelope> };

const bench = (enabled: ReadonlyArray<string> = []): Bench => {
  const mailbox = createMailboxFake();
  const switches = switchesOn(createSwitchStoreFake(enabled));
  let failures = 0;
  const cli = async (...args: string[]): Promise<Envelope> => {
    const program = buildWriteCli({
      graph: mailbox.graph,
      logger: createLoggerFake(),
      fs: createFileSystemFake(),
      runs: recorderOf(createRunJournalFake()),
      switches,
      onCommandError: () => {
        failures += 1;
      },
    });
    const out = await captureStdout(async () => program.parseAsync(['node', 'ask-marcel-office-write', '--output', 'json', ...args]).catch(() => undefined));
    return JSON.parse(out) as Envelope;
  };
  return { mailbox, failures: () => failures, cli };
};

const CREATE = ['create-mail-draft', '--subject', 'Agenda', '--body-content', 'See below.', '--to-recipients', 'robin.chen@contoso.com'];

describe('the write CLI with each command off', () => {
  it('refuses a draft command with the config call, makes no Graph call and reports a failure', async () => {
    const { mailbox, failures, cli } = bench();

    const answer = await cli(...CREATE);

    expect(answer.errorCode).toBe('write_command_off');
    expect(answer.error).toContain('run `ask-marcel-office-write config --enable create-mail-draft`, then run the command again.');
    expect([mailbox.calls, failures()]).toEqual([[], 1]);
  });

  it('refuses a command that deletes', async () => {
    const { mailbox, cli } = bench();

    expect((await cli('delete-mail-draft', '--message-id', 'draft-1')).errorCode).toBe('write_command_off');
    expect(mailbox.calls).toEqual([]);
  });

  it('shows the dry-run of a draft command, and says that the command is off', async () => {
    const { mailbox, failures, cli } = bench();

    const answer = await cli(...CREATE, '--dry-run');

    expect(answer.data).toMatchObject({ dryRun: true, command: 'create-mail-draft', commandOff: true, changes: [{ action: 'create-draft' }] });
    expect(answer.data?.['note']).toStartWith('`create-mail-draft` is off, so only this dry-run is possible: it made no change.');
    expect([mailbox.messages.size, failures()]).toEqual([0, 0]);
  });

  it('does not refuse the undo: an unknown run is not in the journal', async () => {
    expect((await bench().cli('undo', '20261118T090507Z-00000000')).errorCode).toBe('run_not_found');
  });

  it('does not refuse a PDF conversion: it goes to Microsoft 365', async () => {
    const { mailbox, cli } = bench();

    const answer = await cli('convert-mail-attachment-to-pdf', '--message-id', 'm1', '--attachment-id', 'a1');

    expect(answer.errorCode).not.toBe('write_command_off');
    expect(mailbox.calls.length).toBeGreaterThan(0);
  });
});

describe('the write CLI with a command on', () => {
  it('runs that command, and refuses the others', async () => {
    const { mailbox, cli } = bench(['create-mail-draft']);

    expect((await cli(...CREATE)).data).toMatchObject({ id: 'draft-1' });
    expect(mailbox.messages.size).toBe(1);
    expect((await cli('update-mail-draft', '--message-id', 'draft-1', '--subject', 'New')).errorCode).toBe('write_command_off');
  });

  it('shows its dry-run with no note', async () => {
    const answer = await bench(['create-mail-draft']).cli(...CREATE, '--dry-run');

    expect(answer.data).toEqual({ dryRun: true, command: 'create-mail-draft', changes: [{ action: 'create-draft', target: '/me/messages', before: {} }] });
  });
});
