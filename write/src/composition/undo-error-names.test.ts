import { describe, expect, it } from 'bun:test';
import type { RunRecorder } from '@ask-marcel/office-core/use-cases/commands/record-run.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import { switchesAllOn } from '../test-helpers/switch-store-fake.ts';
import { buildWriteCli } from './write-program.ts';
import { buildWriteMcpServer } from './write-server.ts';

// The undo of a run whose draft Microsoft does not let us read: the reason of the
// change that failed is an error inside an answer, and it names the real program.

const RUN = '20261118T090507Z-0a1b2c3d';
const recorder = (): RunRecorder => ({ journal: createRunJournalFake(), now: () => new Date('2026-11-18T09:05:07.000Z'), randomSuffix: () => '0a1b2c3d' });
const refused = async (): Promise<ReturnType<typeof err>> => err({ type: 'api_error', status: 403, message: 'Forbidden. Run `{auth-bin} status`.' });
const REASON = 'Forbidden. Run `ask-marcel-office-auth status`.';
const PARAMS = { subject: 'Agenda', 'body-content': 'Hi.', 'to-recipients': 'kim.lee@contoso.com' };

describe('the undo of a change that Microsoft refuses', () => {
  it('names the real program over MCP', async () => {
    const graph = { ...createMailboxFake().graph, get: refused } as ReturnType<typeof createMailboxFake>['graph'];
    const server = buildWriteMcpServer({ graph, fs: createFileSystemFake(), switches: switchesAllOn(), version: '9.9.9', runs: recorder() });
    const client = new Client({ name: 'test client', version: '1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
    await client.callTool({ name: 'run-write-command', arguments: { command: 'create-mail-draft', params: PARAMS } });

    expect(JSON.stringify(await client.callTool({ name: 'undo', arguments: { runId: RUN } }))).toContain(REASON);
  });

  it('names it on the command line', async () => {
    const graph = { ...createMailboxFake().graph, get: refused } as ReturnType<typeof createMailboxFake>['graph'];
    const runs = recorder();
    const run = async (args: ReadonlyArray<string>): Promise<string> => {
      const written: string[] = [];
      const write = process.stdout.write;
      process.stdout.write = (text: string) => written.push(text) > 0;
      try {
        await buildWriteCli({ graph, logger: createLoggerFake(), fs: createFileSystemFake(), switches: switchesAllOn(), runs }).parseAsync(['bun', 'x', ...args]);
      } finally {
        process.stdout.write = write;
      }
      return written.join('');
    };
    await run(['create-mail-draft', '--subject', 'Agenda', '--body-content', 'Hi.', '--to-recipients', 'kim.lee@contoso.com']);

    expect(await run(['undo', RUN])).toContain(REASON);
  });
});
