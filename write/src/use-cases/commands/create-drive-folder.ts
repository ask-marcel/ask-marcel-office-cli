import { z } from 'zod';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import { parseDriveItemName } from '../../domain/drive-names.ts';
import type { DriveRef } from './drive-items.ts';
import {
  childPath,
  DRIVE_ID_OPTION,
  DRIVE_RESPONSE,
  DRIVE_SCOPES,
  driveItemOf,
  folderPath,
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
 * Makes a folder in a folder of a drive (the root of your OneDrive by
 * default). A name that the parent has already is refused, and the POST asks
 * OneDrive to fail on a name that another writer made in between. The undo
 * moves the folder to the recycle bin while it is empty and has its name.
 */

const schema = z.object({ name: z.string(), driveId: z.string().min(1).optional(), parentId: z.string().min(1).optional() });

type NewFolder = { readonly drive: DriveRef; readonly target: string; readonly child: string; readonly name: string; readonly before: Record<string, string> };

const createOp = (spec: NewFolder): TodoOp => ({
  change: { action: 'create-drive-folder', target: spec.target, before: spec.before },
  recheck: async (reads) => sameChild(reads, spec.child, undefined),
  write: async (graph) => {
    const made = await graph.post(spec.target, { name: spec.name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' });
    const folder = made.ok ? driveItemOf(made.value) : made;
    if (!folder.ok) return outcomeOf(folder);
    const after = { folderId: folder.value.id, name: folder.value.name };
    const undo = { kind: 'delete-created-drive-folder', data: { drive: spec.drive, itemId: folder.value.id, name: folder.value.name } };
    return outcomeOf(ok({ action: 'create-drive-folder', target: spec.target, before: spec.before, after, undo }));
  },
});

const plan: PlanWrite = async (reads, params) => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const drive = parseDriveRef(parsed.value.driveId);
  if (!drive.ok) return drive;
  const parentId = parseOptionalItemId(parsed.value.parentId, '--parent-id');
  if (!parentId.ok) return parentId;
  const name = parseDriveItemName(parsed.value.name, '--name');
  if (!name.ok) return name;
  const path = folderPath(drive.value, parentId.value);
  const parent = await readFolder(reads, path, '--parent-id');
  if (!parent.ok) return parent;
  const child = childPath(path, name.value);
  const existing = await readChild(reads, child);
  if (!existing.ok) return existing;
  if (existing.value !== undefined) return refused('drive_name_exists', `The folder "${parent.value.name}" has an item named "${existing.value.name}". Give another --name.`);
  const before = { parentId: parent.value.id, parent: parent.value.name, name: name.value };
  return ok(todoPlan({ ops: [createOp({ drive: drive.value, target: `${path}/children`, child, name: name.value, before })] }));
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary:
    'Make a folder in a folder of OneDrive or of a drive you can write (the root of your OneDrive by default). A name that the parent has already is refused. The undo moves the folder to the recycle bin while it is empty and has its name.',
  category: 'drive',
  graphMethod: 'POST',
  graphPathTemplate: '/me/drive/root/children, or /drives/{drive-id}/items/{parent-id}/children',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/driveitem-post-children',
  options: [
    { name: 'name', key: 'name', required: true, description: 'The name of the new folder, 1 to 255 characters, with no " * : < > ? / \\ |.' },
    DRIVE_ID_OPTION,
    {
      name: 'parent-id',
      key: 'parentId',
      required: false,
      description: 'The id of the folder that gets the new folder, as list-folder-files or get-drive-item return it. The default is the root of the drive.',
      argumentHint: { kind: 'idOrName' },
    },
  ],
  example: '{write-bin} create-drive-folder --name "Q4" --parent-id "01BYE5RZ6QN3ZWBTUFOFD3GSPGOHDJD36K" --dry-run',
  bodyTemplate: "{ name: '{name}', folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }",
  effect: 'drive-write',
  undo: 'moves the folder to the recycle bin, only while it is empty and has its name',
  scopesRequired: [...DRIVE_SCOPES],
  responseShape: DRIVE_RESPONSE,
};

export { execute, meta, plan, schema };
