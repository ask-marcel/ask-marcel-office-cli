import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import type { MailboxFake } from '../test-helpers/mailbox-fake.ts';
import { createSwitchStoreFake, switchesOn } from '../test-helpers/switch-store-fake.ts';
import type { SwitchStoreFake } from '../test-helpers/switch-store-fake.ts';
import { buildWriteMcpServer } from './write-server.ts';

// With a command on, a misspelled `dryRun` changed the mailbox (MCP audit
// 2026-12-23, G1). A wrong argument now stops each tool of the write server.

type Bench = { readonly mailbox: MailboxFake; readonly store: SwitchStoreFake; readonly client: Client };

const bench = async (): Promise<Bench> => {
  const mailbox = createMailboxFake();
  const store = createSwitchStoreFake(['create-mail-draft', 'delete-mail-draft']);
  const runs = { journal: createRunJournalFake(), now: () => new Date('2026-11-18T09:05:07.000Z'), randomSuffix: () => '0a1b2c3d' };
  const server = buildWriteMcpServer({ graph: mailbox.graph, fs: createFileSystemFake(), switches: switchesOn(store), runs, version: '1.0.0' });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  return { mailbox, store, client };
};

const DRAFT = { command: 'create-mail-draft', params: { subject: 'Agenda', 'body-content': 'Hi.', 'to-recipients': 'kim.lee@contoso.com' } };

const callOn = async (client: Client, name: string, args: Record<string, unknown>): Promise<{ readonly failed: boolean; readonly text: string }> => {
  const answer = (await client.callTool({ name, arguments: args })) as { isError?: boolean; content: ReadonlyArray<{ text?: string }> };
  return { failed: answer.isError === true, text: answer.content.map((part) => part.text ?? '').join('') };
};

describe('a wrong argument on the write server', () => {
  it.each([{ 'dry-run': true }, { dry_run: true }, { dryRun: 'true' }])('makes no draft when create-mail-draft is on and the caller sends %j', async (extra) => {
    const { mailbox, client } = await bench();
    expect((await callOn(client, 'run-write-command', { ...DRAFT, ...extra })).failed).toBe(true);
    expect(mailbox.calls).toEqual([]);
  });

  it('deletes no draft', async () => {
    const { mailbox, client } = await bench();
    await callOn(client, 'run-write-command', DRAFT);
    const before = mailbox.calls.length;
    const { failed, text } = await callOn(client, 'run-destructive-command', { command: 'delete-mail-draft', params: { 'message-id': 'draft-1' }, 'dry-run': true });
    expect(failed).toBe(true);
    expect(text).toContain('Did you mean `dryRun`?');
    expect(mailbox.calls.length).toBe(before);
    expect(mailbox.messages.has('draft-1')).toBe(true);
  });

  it('undoes nothing', async () => {
    const { mailbox, client } = await bench();
    await callOn(client, 'run-write-command', DRAFT);
    const { failed, text } = await callOn(client, 'undo-apply', { runId: '20261118T090507Z-0a1b2c3d', dryRun: true });
    expect(failed).toBe(true);
    expect(text).toContain('`dryRun` is not an argument of this tool, so nothing ran. The arguments are `runId`.');
    expect(mailbox.messages.has('draft-1')).toBe(true);
  });

  it('changes no switch', async () => {
    const { store, client } = await bench();
    const { failed, text } = await callOn(client, 'config', { action: 'enable', commands: 'todo', command: 'create-todo-task' });
    expect(failed).toBe(true);
    expect(text).toContain('Did you mean `commands`?');
    expect(store.enabled()).toEqual(['create-mail-draft', 'delete-mail-draft']);
  });

  it('is impossible in the input schema of each tool', async () => {
    const { tools } = await (await bench()).client.listTools();
    expect(tools.length).toBe(7);
    expect(tools.filter((tool) => tool.inputSchema['additionalProperties'] !== false).map((tool) => tool.name)).toEqual([]);
  });
});
