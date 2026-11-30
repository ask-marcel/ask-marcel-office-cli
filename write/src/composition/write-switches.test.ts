import { describe, expect, it } from 'bun:test';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { buildWriteSwitches, createWriteGate } from './write-switches.ts';

/*
 * The switches of the write bin and of the write library (ADR 0006): the file
 * `write-commands.json` in the `.ask-marcel` folder of the home folder, and the
 * variable ASKMARCEL_WRITE_COMMANDS of the process.
 */

const FILE = join('/home/u', '.ask-marcel', 'write-commands.json');

const gateOn = (content: string | undefined, env: Readonly<Record<string, string | undefined>> = {}): ReturnType<typeof createWriteGate> => {
  const disk = createFileSystemFake();
  if (content !== undefined) disk.seed(FILE, content);
  return createWriteGate(buildWriteSwitches({ home: '/home/u', env, disk }));
};

const DRAFT = { name: 'create-mail-draft', surface: 'cli', dryRun: false } as const;

describe('the gate of the write package', () => {
  it('refuses each command that changes the tenant when the home folder has no file', async () => {
    const verdict = await gateOn(undefined)(DRAFT);

    expect(verdict.ok ? verdict.value : verdict.error.code).toBe('write_command_off');
    expect(verdict.ok ? '' : verdict.error.message).toContain('`ask-marcel-office-write config --enable create-mail-draft`');
  });

  it('passes a command that the file of the home folder names', async () => {
    expect(await gateOn('{"version":1,"enabled":["create-mail-draft"]}')(DRAFT)).toStrictEqual({ ok: true, value: {} });
  });

  it('passes a command that ASKMARCEL_WRITE_COMMANDS names', async () => {
    expect(await gateOn(undefined, { ASKMARCEL_WRITE_COMMANDS: 'mail-drafts' })(DRAFT)).toStrictEqual({ ok: true, value: {} });
  });

  it('passes a command that the program turns on', async () => {
    const gate = createWriteGate(buildWriteSwitches({ home: '/home/u', env: {}, disk: createFileSystemFake(), enabledInCode: 'create-mail-draft' }));

    expect(await gate({ ...DRAFT, surface: 'mcp' })).toStrictEqual({ ok: true, value: {} });
  });

  it('takes the home folder and the variable of this process when none is given', () => {
    expect(buildWriteSwitches().store.path).toBe(join(homedir(), '.ask-marcel', 'write-commands.json'));
  });
});
