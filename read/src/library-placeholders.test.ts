import { describe, expect, it } from 'bun:test';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import type { Command, ReadGraph } from './index.ts';
import { commands } from './index.ts';

// A program that uses the library reads the texts of a command with no shell
// between them. The CLI and the MCP shells fill the bin placeholders when they
// print, so the registry of the library entry must fill them itself. Each read
// command runs here on a graph that refuses each call with a message that
// holds the four placeholders, as the 403 of a missing scope does.

const PLACEHOLDER = /\{(?:(?:auth|read|write)-)?bin\}/;
const REFUSAL = 'Missing scope. Run `{auth-bin} status`, `{bin} help-json`, `{read-bin} list-drives` or `{write-bin} config`.';
const FILLED_REFUSAL =
  'Missing scope. Run `ask-marcel-office-auth status`, `ask-marcel-office-read help-json`, `ask-marcel-office-read list-drives` or `ask-marcel-office-write config`.';

const refuse = async (): Promise<never> => err({ type: 'api_error', status: 403, message: REFUSAL }) as never;

// Each member of the read graph refuses.
const refusingGraph = (): ReadGraph => fakeReadGraph(Object.fromEntries(Object.keys(fakeReadGraph()).map((member) => [member, refuse])));

// One value for each option of the command, so that the run can get to the graph.
const eachOption = (command: Command): Record<string, string> => Object.fromEntries(command.meta.options.map((option) => [option.key, 'x']));

type Run = { readonly where: string; readonly failed: boolean; readonly text: string };

const runOf = async (where: string, result: ReturnType<Command['execute']>): Promise<Run> => {
  const settled = await result;
  return { where, failed: !settled.ok, text: JSON.stringify(settled) };
};

const sweep = async (): Promise<ReadonlyArray<Run>> => {
  const runs: Run[] = [];
  for (const [name, command] of Object.entries(commands)) {
    runs.push(await runOf(`${name} with no param`, command.execute(refusingGraph(), {})));
    runs.push(await runOf(`${name} with each option`, command.execute(refusingGraph(), eachOption(command))));
  }
  return runs;
};

describe('the texts that the read library gives to a program', () => {
  it('hold no bin placeholder in the result of each command that fails, with no param and with each option set', async () => {
    const runs = await sweep();
    expect(runs.filter((run) => PLACEHOLDER.test(run.text)).map((run) => run.where)).toEqual([]);
    expect(runs.filter((run) => run.failed).length).toBeGreaterThan(Object.keys(commands).length);
  });

  it('name the bins of the three packages in the message of a Graph refusal', async () => {
    expect(await commands['get-current-user']?.execute(refusingGraph(), {})).toEqual(err({ type: 'api_error', status: 403, message: FILLED_REFUSAL }));
  });

  it('hold no bin placeholder in the meta of each command, and name the read bin in an example', () => {
    expect(Object.entries(commands).flatMap(([name, command]) => (PLACEHOLDER.test(JSON.stringify(command.meta)) ? [name] : []))).toEqual([]);
    expect(commands['list-drives']?.meta.example).toBe('ask-marcel-office-read list-drives');
  });

  it('hold no bin placeholder in the result of a local command that cannot read its file', async () => {
    for (const name of ['convert-local-file-to-markdown', 'extract-local-file-images']) {
      const result = await commands[name]?.executeLocal?.({ readBytes: async () => err({ type: 'io_failed', message: REFUSAL }) } as never, { path: 'report.docx' });
      expect([name, result?.ok, PLACEHOLDER.test(JSON.stringify(result))]).toEqual([name, false, false]);
    }
  });
});
