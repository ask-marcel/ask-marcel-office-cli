import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { LocalFile, LocalFileReader } from '@ask-marcel/office-core/use-cases/commands/read-local-file.ts';
import { readLocalFile } from '@ask-marcel/office-core/use-cases/commands/read-local-file.ts';
import type { GraphReads, PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import { contentTypeOf } from '../../domain/attachment-content-type.ts';
import type { DriveItemName } from '../../domain/drive-names.ts';
import { parseDriveItemName } from '../../domain/drive-names.ts';
import type { DriveItem, DriveRef } from './drive-items.ts';
import {
  childPath,
  DRIVE_ID_OPTION,
  DRIVE_RESPONSE,
  DRIVE_SCOPES,
  driveItemOf,
  folderPath,
  itemPath,
  parseDriveRef,
  parseOptionalItemId,
  readChild,
  readFolder,
  sameChild,
} from './drive-items.ts';
import { createExecute, parseParams } from './mail-state-command.ts';
import type { TodoOp } from './todo-batch.ts';
import { outcomeOf, todoPlan } from './todo-batch.ts';
import { refused } from './planner-reader.ts';

/*
 * Puts a local file in a folder of a drive (the root of your OneDrive by
 * default). A name that the folder has already is refused, unless --replace
 * true: OneDrive then keeps the old content as a version, and the undo gives
 * it back. A new file goes to the recycle bin in the undo.
 */

const UPLOAD_MAX_BYTES = 150_000_000;

const schema = z.object({
  file: z.string().min(1),
  driveId: z.string().min(1).optional(),
  folderId: z.string().min(1).optional(),
  name: z.string().optional(),
  replace: z.enum(['true', 'false']).optional(),
});

const versionsSchema = z.object({ value: z.array(z.object({ id: z.string() }).loose()) }).loose();

// The id of the version of the file now, which the undo of a replace restores.
const currentVersion = async (reads: GraphReads, drive: DriveRef, item: DriveItem): Promise<Result<string, GraphError>> => {
  const read = await reads.get(`${itemPath(drive, item.id)}/versions`);
  if (!read.ok) return read;
  const id = versionsSchema.safeParse(read.value).data?.value[0]?.id;
  return id === undefined ? refused('drive_file_no_version', `The file "${item.name}" has no version that the undo could restore, so it is not replaced.`) : ok(id);
};

// What a name that the folder has already gives: a refusal, or the before fields of a replace.
const replaceOf = async (reads: GraphReads, drive: DriveRef, existing: DriveItem, replace: boolean): Promise<Result<Record<string, string>, GraphError>> => {
  if (existing.folder !== undefined)
    return refused('drive_name_is_folder', `The folder has a folder named "${existing.name}". A file cannot replace a folder: give another --name.`);
  if (!replace)
    return refused(
      'drive_file_exists',
      `The folder has a file named "${existing.name}". Give --replace true to replace it (OneDrive keeps the old content as a version), or give another --name.`
    );
  const version = await currentVersion(reads, drive, existing);
  return version.ok ? ok({ replaces: existing.id, previousVersion: version.value }) : version;
};

type Upload = { readonly target: string; readonly bytes: Uint8Array; readonly name: string; readonly before: Record<string, string>; readonly existing: DriveItem | undefined };

const uploadOp = (drive: DriveRef, upload: Upload): TodoOp => ({
  change: { action: 'upload-drive-file', target: upload.target, before: upload.before },
  recheck: async (reads) => sameChild(reads, upload.target, upload.existing),
  write: async (graph) => {
    const put = await graph.put(upload.target, upload.bytes, contentTypeOf(upload.name));
    const item = put.ok ? driveItemOf(put.value) : put;
    if (!item.ok) return outcomeOf(item);
    const file = { drive, itemId: item.value.id, cTag: item.value.cTag ?? '' };
    const version = upload.before['previousVersion'];
    const undo = version === undefined ? { kind: 'delete-uploaded-drive-file', data: file } : { kind: 'restore-drive-file-version', data: { ...file, versionId: version } };
    const after = { itemId: item.value.id, webUrl: item.value.webUrl ?? '', size: String(item.value.size ?? upload.bytes.byteLength) };
    return outcomeOf(ok({ action: 'upload-drive-file', target: upload.target, before: upload.before, after, undo }));
  },
});

// The params checked, before any read of OneDrive.
type Checked = { readonly drive: DriveRef; readonly folder: string; readonly replace: boolean; readonly name: DriveItemName | undefined };

const checked = (params: Record<string, string>): Result<Checked & { readonly file: string }, GraphError> => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const drive = parseDriveRef(parsed.value.driveId);
  if (!drive.ok) return drive;
  const folderId = parseOptionalItemId(parsed.value.folderId, '--folder-id');
  if (!folderId.ok) return folderId;
  const name = parsed.value.name === undefined ? ok(undefined) : parseDriveItemName(parsed.value.name, '--name');
  if (!name.ok) return name;
  return ok({ drive: drive.value, folder: folderPath(drive.value, folderId.value), replace: parsed.value.replace === 'true', name: name.value, file: parsed.value.file });
};

// The upload of the local file into the folder, after the reads that the plan needs.
const uploadOf = async (reads: GraphReads, params: Checked, file: LocalFile): Promise<Result<Upload, GraphError>> => {
  const name = params.name === undefined ? parseDriveItemName(file.name, '--file') : ok(params.name);
  if (!name.ok) return name;
  const folder = await readFolder(reads, params.folder, '--folder-id');
  if (!folder.ok) return folder;
  const target = childPath(params.folder, name.value);
  const existing = await readChild(reads, target);
  if (!existing.ok) return existing;
  const replace = existing.value === undefined ? ok({}) : await replaceOf(reads, params.drive, existing.value, params.replace);
  if (!replace.ok) return replace;
  const before = { folderId: folder.value.id, folder: folder.value.name, name: name.value, size: String(file.bytes.byteLength), ...replace.value };
  return ok({ target, bytes: file.bytes, name: name.value, before, existing: existing.value });
};

const plan: PlanWrite = async (reads, params, files?: LocalFileReader) => {
  const input = checked(params);
  if (!input.ok) return input;
  const file = await readLocalFile(files, input.value.file, UPLOAD_MAX_BYTES);
  if (!file.ok) return file;
  const upload = await uploadOf(reads, input.value, file.value);
  return upload.ok ? ok(todoPlan({ ops: [uploadOp(input.value.drive, upload.value)] })) : upload;
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary: `Put a local file of at most ${UPLOAD_MAX_BYTES} bytes in a folder of OneDrive or of a drive you can write (the root of your OneDrive by default). A name that the folder has already is refused, unless --replace true. The undo moves a new file to the recycle bin, or gives a replaced file its previous version back, only if nobody changed the file after the run.`,
  category: 'drive',
  graphMethod: 'PUT',
  graphPathTemplate:
    '/me/drive/root:/{name}:/content, or /drives/{drive-id}/items/{folder-id}:/{name}:/content (an upload session from 4 MB); with {replace} true, GET <the file>/versions first',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/driveitem-put-content',
  options: [
    {
      name: 'file',
      key: 'file',
      required: true,
      description: `A local file of at most ${UPLOAD_MAX_BYTES} bytes. A relative path starts from the folder the CLI runs in.`,
    },
    DRIVE_ID_OPTION,
    {
      name: 'folder-id',
      key: 'folderId',
      required: false,
      description: 'The id of the folder, as list-folder-files or get-drive-item return it. The default is the root of the drive.',
      argumentHint: { kind: 'idOrName' },
    },
    { name: 'name', key: 'name', required: false, description: 'The name of the file in OneDrive. The default is the name of the local file.' },
    {
      name: 'replace',
      key: 'replace',
      required: false,
      description:
        'true to replace a file of the same name: OneDrive keeps its old content as a version, which the undo restores. The default is false: a name that the folder has already is refused.',
      argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
    },
  ],
  example: '{write-bin} upload-drive-file --file ./report.pdf --folder-id "01BYE5RZ6QN3ZWBTUFOFD3GSPGOHDJD36K" --dry-run',
  bodyTemplate: 'the bytes of {file}',
  effect: 'drive-write',
  undo: 'moves a new file to the recycle bin, or restores the previous version of a replaced file, only if its content did not change after the run',
  scopesRequired: [...DRIVE_SCOPES],
  responseShape: DRIVE_RESPONSE,
};

export { execute, meta, plan, schema };
