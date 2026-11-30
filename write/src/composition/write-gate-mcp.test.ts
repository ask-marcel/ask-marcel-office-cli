import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import type { MailboxFake } from '../test-helpers/mailbox-fake.ts';
import { recorderOf } from '../test-helpers/run-write.ts';
import { createSwitchStoreFake, switchesOn } from '../test-helpers/switch-store-fake.ts';
import type { SwitchStoreFake } from '../test-helpers/switch-store-fake.ts';
import { buildWriteMcpServer } from './write-server.ts';

/*
 * The gate on the write MCP server (ADR 0006), with a fake mailbox and a fake
 * store of the switches: run-write-command and run-destructive-command refuse a
 * command that is off before any Graph call, and name the config tool. The
 * dry-run and the undo tools are never refused. The server reads the store at
 * each call, so a change is in effect with no restart.
 */

type Bench = { readonly mailbox: MailboxFake; readonly store: SwitchStoreFake; readonly client: Client };

const bench = async (enabled: ReadonlyArray<string> = []): Promise<Bench> => {
  const mailbox = createMailboxFake();
  const store = createSwitchStoreFake(enabled);
  const server = buildWriteMcpServer({ graph: mailbox.graph, fs: createFileSystemFake(), runs: recorderOf(createRunJournalFake()), switches: switchesOn(store), version: '1.0.0' });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  return { mailbox, store, client };
};

type ToolAnswer = { readonly isError?: boolean; readonly content: ReadonlyArray<{ readonly text?: string }> };

const call = async (client: Client, name: string, args: Record<string, unknown>): Promise<{ readonly failed: boolean; readonly text: string }> => {
  const answer = (await client.callTool({ name, arguments: args })) as ToolAnswer;
  return { failed: answer.isError === true, text: answer.content.map((part) => part.text ?? '').join('') };
};

const PARAMS = { subject: 'Agenda', 'body-content': 'Hi.', 'to-recipients': 'kim.lee@contoso.com' };
const CREATE = { command: 'create-mail-draft', params: PARAMS };

describe('the write MCP server with each command off', () => {
  it('refuses a draft command on run-write-command with the call of the config tool, and makes no Graph call', async () => {
    const { mailbox, client } = await bench();

    const answer = await call(client, 'run-write-command', CREATE);

    expect(answer.failed).toBe(true);
    expect(answer.text).toContain('`create-mail-draft` is off');
    expect(answer.text).toContain('call the tool `config` with {"action":"enable","commands":"create-mail-draft"}, then call the command again.');
    expect(answer.text).toContain('code: write_command_off');
    expect(mailbox.calls).toEqual([]);
  });

  it('refuses a command that deletes on run-destructive-command', async () => {
    const { mailbox, client } = await bench();

    const answer = await call(client, 'run-destructive-command', { command: 'delete-mail-draft', params: { 'message-id': 'draft-1' } });

    expect([answer.failed, answer.text.includes('`delete-mail-draft` is off')]).toEqual([true, true]);
    expect(mailbox.calls).toEqual([]);
  });

  it('shows a dry-run, and says that the command is off', async () => {
    const { mailbox, client } = await bench();

    const answer = await call(client, 'run-write-command', { ...CREATE, dryRun: true });

    expect(answer.failed).toBe(false);
    expect(answer.text).toContain('dryRun: true');
    expect(answer.text).toContain('commandOff: true');
    expect(answer.text).toContain('call the tool `config` with {"action":"enable","commands":"create-mail-draft"}.');
    expect(mailbox.messages.size).toBe(0);
  });

  it('does not refuse the undo tools: an unknown run is not in the journal', async () => {
    const { client } = await bench();

    expect((await call(client, 'undo', { runId: '20261118T090507Z-00000000' })).text).toContain('run_not_found');
    expect((await call(client, 'undo-apply', { runId: '20261118T090507Z-00000000' })).text).toContain('run_not_found');
  });

  it('runs the command after the store turns it on, with no new server', async () => {
    const { mailbox, store, client } = await bench();
    expect((await call(client, 'run-write-command', CREATE)).failed).toBe(true);

    await store.save(['create-mail-draft']);

    expect((await call(client, 'run-write-command', CREATE)).failed).toBe(false);
    expect(mailbox.messages.size).toBe(1);
  });
});
