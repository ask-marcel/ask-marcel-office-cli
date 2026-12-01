import { describe, expect, it } from 'bun:test';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import { libraryCommandsFor } from './composition/write-library-commands.ts';
import type { Command, WriteGraph } from './index.ts';
import { commands, createWriteCommands } from './index.ts';

// A program that uses the library reads the texts of a command with no shell
// between them, so the registry of the library entry fills the bin
// placeholders itself. Each write command runs here on a graph that refuses
// each call with a message that holds the four placeholders. The switches come
// from a virtual home, never from the file of this computer.

const PLACEHOLDER = /\{(?:(?:auth|read|write)-)?bin\}/;
const REFUSAL = 'Missing scope. Run `{auth-bin} status`, `{bin} help-json`, `{read-bin} list-drives` or `{write-bin} config`.';
const FILLED_REFUSAL =
  'Missing scope. Run `ask-marcel-office-auth status`, `ask-marcel-office-write help-json`, `ask-marcel-office-read list-drives` or `ask-marcel-office-write config`.';

const refuse = async (): Promise<never> => err({ type: 'api_error', status: 403, message: REFUSAL }) as never;

const refusingGraph = (): WriteGraph => fakeWriteGraph(Object.fromEntries(Object.keys(fakeWriteGraph()).map((member) => [member, refuse])));

// The registry of the library entry, with the switches of a virtual home: all the commands on, or none.
const registry = (enabledInCode?: string): Readonly<Record<string, Command>> =>
  libraryCommandsFor({ home: '/home/u', env: {}, disk: createFileSystemFake(), ...(enabledInCode === undefined ? {} : { enabledInCode }) });

const eachOption = (command: Command): Record<string, string> => Object.fromEntries(command.meta.options.map((option) => [option.key, 'x']));

type Run = { readonly where: string; readonly failed: boolean; readonly text: string };

const settle = async (where: string, result: Promise<{ readonly ok: boolean }> | undefined): Promise<ReadonlyArray<Run>> => {
  if (result === undefined) return [];
  const settled = await result;
  return [{ where, failed: !settled.ok, text: JSON.stringify(settled) }];
};

const sweep = async (enabledInCode?: string): Promise<ReadonlyArray<Run>> => {
  const runs: Run[] = [];
  for (const [name, command] of Object.entries(registry(enabledInCode))) {
    for (const params of [{}, eachOption(command)]) {
      runs.push(...(await settle(`${name} execute`, command.execute(refusingGraph(), params))));
      runs.push(...(await settle(`${name} plan`, command.plan?.(refusingGraph(), params))));
    }
  }
  return runs;
};

describe('the texts that the write library gives to a program', () => {
  it('hold no bin placeholder in the result of each command that is on and fails, for execute and for plan', async () => {
    const runs = await sweep('all');
    expect(runs.filter((run) => PLACEHOLDER.test(run.text)).map((run) => run.where)).toEqual([]);
    expect(runs.filter((run) => run.failed).length).toBeGreaterThan(Object.keys(commands).length);
  });

  it('hold no bin placeholder in the refusal of each command that is off', async () => {
    const runs = await sweep();
    expect(runs.filter((run) => PLACEHOLDER.test(run.text)).map((run) => run.where)).toEqual([]);
  });

  it('name the bins of the three packages in the message of a Graph refusal', async () => {
    const result = await registry('all')['create-mail-draft']?.execute(refusingGraph(), { subject: 'Agenda', bodyContent: 'Hi.', toRecipients: 'kim.lee@contoso.com' });
    expect(result).toEqual(err({ type: 'api_error', status: 403, message: FILLED_REFUSAL }));
  });

  it('hold no bin placeholder in the meta of each command of the two registries of the entry, and name the write bin in an example', () => {
    for (const exported of [commands, createWriteCommands()]) {
      expect(Object.entries(exported).flatMap(([name, command]) => (PLACEHOLDER.test(JSON.stringify(command.meta)) ? [name] : []))).toEqual([]);
      expect(exported['create-mail-draft']?.meta.example.startsWith('ask-marcel-office-write create-mail-draft ')).toBe(true);
    }
  });
});
