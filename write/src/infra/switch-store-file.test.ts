import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createSwitchStore, switchFilePath } from './switch-store-file.ts';
import type { SwitchDisk } from './switch-store-file.ts';

const PATH = switchFilePath('/home/u');

const storeOn = (content?: string): { readonly store: ReturnType<typeof createSwitchStore>; readonly disk: ReturnType<typeof createFileSystemFake> } => {
  const disk = createFileSystemFake();
  if (content !== undefined) disk.seed(PATH, content);
  return { store: createSwitchStore(PATH, disk), disk };
};

const loaded = async (content?: string): Promise<unknown> => {
  const result = await storeOn(content).store.load();
  return result.ok ? result.value : result.error;
};

const UNREADABLE = { type: 'unreadable', message: `${PATH} does not hold the version 1 format (a \`version\` of 1 and an \`enabled\` list of names).` };

describe('the file of the command switches', () => {
  it('is write-commands.json in the .ask-marcel folder of the home folder', () => {
    expect(PATH).toBe(join('/home/u', '.ask-marcel', 'write-commands.json'));
    expect(storeOn().store.path).toBe(PATH);
  });

  it('gives no command when the file is absent', async () => {
    expect(await loaded()).toStrictEqual([]);
  });

  it('gives the names of the file', async () => {
    expect(await loaded('{"version":1,"enabled":["create-mail-draft","create-todo-task"]}')).toStrictEqual(['create-mail-draft', 'create-todo-task']);
  });

  it('writes the names whole, with the version, as a file that only the user can read', async () => {
    const { store, disk } = storeOn();

    const saved = await store.save(['create-mail-draft']);

    expect(saved.ok).toBe(true);
    expect(disk.snapshot(PATH)).toBe('{\n  "version": 1,\n  "enabled": [\n    "create-mail-draft"\n  ]\n}\n');
    expect(disk.snapshotMode(PATH)).toBe(0o600);
    expect((await store.load()).ok).toBe(true);
  });

  it('says that a file that is not JSON cannot be read', async () => {
    expect(await loaded('{"version":1,')).toMatchObject({ type: 'unreadable', message: expect.stringContaining(`${PATH} is not JSON: `) });
  });

  it.each([
    ['another version', '{"version":2,"enabled":[]}'],
    ['no list', '{"version":1}'],
    ['a list that holds a value that is not a name', '{"version":1,"enabled":["create-mail-draft",7]}'],
    ['a value that is not an object', 'null'],
  ])('says that a file with %s cannot be read', async (_label, content) => {
    expect(await loaded(content)).toStrictEqual(UNREADABLE);
  });

  it('says that the file cannot be read when the disk refuses the read, and gives the disk error when it refuses the write', async () => {
    const disk: SwitchDisk = {
      readJson: async () => err({ type: 'io_failed', message: 'EACCES: permission denied' }),
      writeTextAtomic: async () => err({ type: 'io_failed', message: 'ENOSPC: no space left' }),
    };
    const store = createSwitchStore(PATH, disk);

    expect(await store.load()).toStrictEqual(err({ type: 'unreadable', message: `${PATH} cannot be read: EACCES: permission denied` }));
    expect(await store.save([])).toStrictEqual(err({ type: 'io_failed', message: `${PATH} cannot be written: ENOSPC: no space left` }));
  });
});
