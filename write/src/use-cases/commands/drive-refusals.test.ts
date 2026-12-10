import { describe, expect, it } from 'bun:test';
import { createDriveStoreFake } from '../../test-helpers/drive-store-fake.ts';
import { createLocalBytesFake, utf8Bytes } from '../../test-helpers/local-bytes-fake.ts';
import { runWrite } from '../../test-helpers/run-write.ts';

/*
 * The full refusals of the OneDrive commands, with the option that each one
 * names, and the rules of a name that OneDrive accepts: 1 to 255 characters,
 * no forbidden character, no space at the start or the end, no "." at the end.
 */

const disk = createLocalBytesFake({ './report.pdf': utf8Bytes('report'), './budget.xlsx': utf8Bytes('budget v2'), './notes.': utf8Bytes('n'), './Reports': utf8Bytes('x') });

const LONG = `x/${'y'.repeat(48)}`;

const badId = (what: string, shown: string): Record<string, unknown> => ({
  error: {
    message: `${what}: "${shown}" is not the id of a drive or of a drive item. Such an id has only letters, digits, "_", "-", "=" and "!", as list-drives, list-folder-files and get-drive-item return it.`,
    code: 'invalid_id',
    source: 'validation',
  },
});

const badName = (what: string, shown: string): Record<string, unknown> => ({
  error: {
    message: `${what}: OneDrive cannot keep an item of the name "${shown}". Use a name of 1 to 255 characters, with no " * : < > ? / \\ |, no space at the start or the end, and no "." at the end.`,
    code: 'drive_name_invalid',
    source: 'validation',
  },
});

const refusal = (code: string, message: string): Record<string, unknown> => ({ error: { message, code, source: 'validation' } });

const upload = async (params: Record<string, string>): Promise<Record<string, unknown>> =>
  runWrite(createDriveStoreFake().graph, 'upload-drive-file', params, { dryRun: true, files: disk });

const folder = async (params: Record<string, string>): Promise<Record<string, unknown>> => runWrite(createDriveStoreFake().graph, 'create-drive-folder', params, { dryRun: true });

const targetOf = (answer: Record<string, unknown>): unknown => (answer['changes'] as ReadonlyArray<{ target: string }> | undefined)?.[0]?.target;

describe('the refusals of the ids of the OneDrive commands', () => {
  it('names --drive-id, --folder-id and --parent-id, and shows the first 40 characters of the id', async () => {
    const shown = LONG.slice(0, 40);
    expect(await upload({ file: './report.pdf', driveId: LONG })).toStrictEqual(badId('--drive-id', shown));
    expect(await upload({ file: './report.pdf', folderId: LONG })).toStrictEqual(badId('--folder-id', shown));
    expect(await folder({ name: 'Q4', parentId: LONG })).toStrictEqual(badId('--parent-id', shown));
    expect(await folder({ name: 'Q4', driveId: LONG })).toStrictEqual(badId('--drive-id', shown));
    expect(await folder({ name: 'Q4', driveId: '' })).toMatchObject({ error: { source: 'validation' } });
  });

  it('makes a folder at the root of the drive b!abc when no --parent-id is given', async () => {
    expect(targetOf(await folder({ name: 'Q4', driveId: 'b!abc' }))).toBe('/drives/b!abc/root/children');
  });

  it('refuses a --folder-id and a --parent-id that are files, and names the option', async () => {
    expect(await upload({ file: './report.pdf', folderId: 'file-notes' })).toStrictEqual(
      refusal('drive_item_not_a_folder', '--folder-id: the item "notes.txt" is a file, not a folder. Give the id of a folder.')
    );
    expect(await folder({ name: 'Q4', parentId: 'file-notes' })).toStrictEqual(
      refusal('drive_item_not_a_folder', '--parent-id: the item "notes.txt" is a file, not a folder. Give the id of a folder.')
    );
  });
});

describe('the refusals of the names of the OneDrive commands', () => {
  it('refuses an empty name, a name of 256 characters, a space at the start, a "." at the end and a forbidden character', async () => {
    expect(await folder({ name: '' })).toStrictEqual(badName('--name', ''));
    expect(await folder({ name: 'a'.repeat(256) })).toStrictEqual(badName('--name', 'a'.repeat(40)));
    expect(await folder({ name: ' Q4' })).toStrictEqual(badName('--name', ' Q4'));
    expect(await folder({ name: 'Q4.' })).toStrictEqual(badName('--name', 'Q4.'));
    expect(await upload({ file: './report.pdf', name: 'report?.pdf' })).toStrictEqual(badName('--name', 'report?.pdf'));
  });

  it('accepts a name of 255 characters and a name that starts with "."', async () => {
    const long = await folder({ name: 'a'.repeat(255) });
    expect((long['changes'] as ReadonlyArray<{ before: { name: string } }>)[0]?.before.name).toBe('a'.repeat(255));
    expect(targetOf(await upload({ file: './report.pdf', name: '.hidden' }))).toBe('/me/drive/root:/.hidden');
  });

  it('refuses the name of the local file notes. and names --file', async () => {
    expect(await upload({ file: './notes.' })).toStrictEqual(badName('--file', 'notes.'));
  });

  it('puts the file under --name when it is given', async () => {
    expect(targetOf(await upload({ file: './report.pdf', name: 'final.pdf' }))).toBe('/me/drive/root:/final.pdf');
  });
});

describe('the refusals of a name that the folder has already', () => {
  it('gives the whole text of each refusal', async () => {
    expect(await upload({ file: './budget.xlsx' })).toStrictEqual(
      refusal(
        'drive_file_exists',
        'The folder has a file named "budget.xlsx". Give --replace true to replace it (OneDrive keeps the old content as a version), or give another --name.'
      )
    );
    expect(await upload({ file: './Reports', replace: 'true' })).toStrictEqual(
      refusal('drive_name_is_folder', 'The folder has a folder named "Reports". A file cannot replace a folder: give another --name.')
    );
    expect(await folder({ name: 'reports' })).toStrictEqual(refusal('drive_name_exists', 'The folder "root" has an item named "Reports". Give another --name.'));
  });

  it('refuses a --replace value other than true or false', async () => {
    expect(await upload({ file: './budget.xlsx', replace: 'yes' })).toMatchObject({ error: { source: 'validation' } });
    expect(await upload({ file: './budget.xlsx', replace: 'false' })).toMatchObject({ error: { code: 'drive_file_exists' } });
  });
});
