import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { DriveItemName, DriveObjectId } from '../../domain/drive-names.ts';
import { driveObjectIdSchema, parseDriveItemName, parseDriveObjectId } from '../../domain/drive-names.ts';
import type { DriveItem, DriveRef } from './drive-items.ts';
import {
  DRIVE_ID_OPTION,
  DRIVE_RESPONSE,
  DRIVE_SCOPES,
  ITEM_ID_OPTION,
  itemPath,
  parseDriveRef,
  readDriveItem,
  readFolder,
  readItemNotRoot,
  childFreeFor,
  freeChildPath,
} from './drive-items.ts';
import { createExecute, parseParams } from './mail-state-command.ts';
import type { TodoOp } from './todo-batch.ts';
import { outcomeOf, todoPlan } from './todo-batch.ts';
import { unreadable } from './todo-reader.ts';

/*
 * Copies a file or a folder to a folder of the same drive or of another drive.
 * OneDrive copies in the background: the run waits until OneDrive completes
 * the copy, up to 60 s. A folder that has an item of the name of the copy is
 * refused. The undo moves the copy to the recycle bin while its content did not
 * change.
 */

const schema = z.object({
  itemId: z.string(),
  toFolderId: z.string(),
  toDriveId: z.string().optional(),
  name: z.string().optional(),
  driveId: z.string().min(1).optional(),
});

const monitorSchema = z.object({ resourceId: driveObjectIdSchema }).loose();

type Copy = {
  readonly toDrive: DriveRef;
  readonly target: string;
  readonly child: string;
  readonly body: Record<string, unknown>;
  readonly to: DriveItem;
  readonly before: Record<string, string>;
};

// The copy as OneDrive made it, read again for its web URL and its cTag.
const madeCopy = async (graph: WriteGraph, spec: Copy): Promise<Result<DriveItem, GraphError>> => {
  const done = await graph.postAndWait(spec.target, spec.body);
  if (!done.ok) {
    if (done.error.code !== 'long_action_still_running') return done;
    const message = `OneDrive did not complete the copy in 60 s. It continues the copy, but this run has no undo for it. Look in the folder "${spec.to.name}" in some minutes, and move the copy to the recycle bin by hand if you do not want it.`;
    return err({ ...done.error, message });
  }
  const monitor = monitorSchema.safeParse(done.value);
  if (!monitor.success) return err(unreadable('a copy monitor'));
  return readDriveItem(graph, itemPath(spec.toDrive, monitor.data.resourceId));
};

const copyOp = (spec: Copy): TodoOp => ({
  change: { action: 'copy-drive-item', target: spec.target, before: spec.before },
  recheck: async (reads) => childFreeFor(reads, spec.child, undefined),
  write: async (graph) => {
    const copy = await madeCopy(graph, spec);
    if (!copy.ok) return outcomeOf(copy);
    const after = { itemId: copy.value.id, name: copy.value.name, webUrl: copy.value.webUrl ?? '' };
    const undo = { kind: 'delete-copied-drive-item', data: { drive: spec.toDrive, itemId: copy.value.id, cTag: copy.value.cTag ?? '' } };
    return outcomeOf(ok({ action: 'copy-drive-item', target: spec.target, before: spec.before, after, undo }));
  },
});

type Input = {
  readonly drive: DriveRef;
  readonly toDrive: DriveRef;
  readonly itemId: DriveObjectId;
  readonly toId: DriveObjectId;
  readonly name: Result<DriveItemName, GraphError> | undefined;
};

const inputOf = (params: Record<string, string>): Result<Input, GraphError> => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const drive = parseDriveRef(parsed.value.driveId);
  if (!drive.ok) return drive;
  const toDrive = parsed.value.toDriveId === undefined ? drive : parseDriveObjectId(parsed.value.toDriveId, '--to-drive-id');
  if (!toDrive.ok) return toDrive;
  const itemId = parseDriveObjectId(parsed.value.itemId, '--item-id');
  if (!itemId.ok) return itemId;
  const toId = parseDriveObjectId(parsed.value.toFolderId, '--to-folder-id');
  if (!toId.ok) return toId;
  const name = parsed.value.name === undefined ? undefined : parseDriveItemName(parsed.value.name, '--name');
  return name?.ok === false ? name : ok({ drive: drive.value, toDrive: toDrive.value, itemId: itemId.value, toId: toId.value, name });
};

// The drive id of the folder that gets the copy: the id given, or the id of the OneDrive of the user as Graph shows it on the folder.
const driveIdOf = (toDrive: DriveRef, to: DriveItem): string | undefined => (toDrive === 'me' ? to.parentReference?.driveId : toDrive);

const plan: PlanWrite = async (reads, params) => {
  const input = inputOf(params);
  if (!input.ok) return input;
  const { drive, toDrive } = input.value;
  const item = await readItemNotRoot(reads, itemPath(drive, input.value.itemId));
  if (!item.ok) return item;
  const toPath = itemPath(toDrive, input.value.toId);
  const to = await readFolder(reads, toPath, '--to-folder-id');
  if (!to.ok) return to;
  const name = input.value.name ?? parseDriveItemName(item.value.name, '--item-id');
  if (!name.ok) return name;
  const child = await freeChildPath(reads, { path: toPath, name: to.value.name }, name.value, undefined, 'Give another --name.');
  if (!child.ok) return child;
  const driveId = driveIdOf(toDrive, to.value);
  const body = { parentReference: { ...(driveId === undefined ? {} : { driveId }), id: to.value.id }, name: name.value };
  const before = { itemId: item.value.id, name: item.value.name, toId: to.value.id, to: to.value.name, copyName: name.value };
  const target = `${itemPath(drive, input.value.itemId)}/copy`;
  return ok(todoPlan({ ops: [copyOp({ toDrive, target, child: child.value, body, to: to.value, before })] }));
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary:
    'Copy a file or a folder to a folder of the same drive or of another drive you can write. OneDrive copies in the background, and the run waits up to 60 s for the end. A folder that has an item of the name of the copy is refused. The undo moves the copy to the recycle bin while its content did not change.',
  category: 'drive',
  graphMethod: 'POST',
  graphPathTemplate: '/me/drive/items/{item-id}/copy, or /drives/{drive-id}/items/{item-id}/copy',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/driveitem-copy',
  options: [
    ITEM_ID_OPTION,
    {
      name: 'to-folder-id',
      key: 'toFolderId',
      required: true,
      description: 'The id of the folder that gets the copy, as list-folder-files or get-drive-item return it.',
      argumentHint: { kind: 'idOrName' },
    },
    {
      name: 'to-drive-id',
      key: 'toDriveId',
      required: false,
      description: 'The id of the drive of --to-folder-id, as list-drives or list-accessible-drives return it. The default is the drive of the item.',
    },
    { name: 'name', key: 'name', required: false, description: 'The name of the copy, 1 to 255 characters, with no " * : < > ? / \\ |. The default is the name of the item.' },
    DRIVE_ID_OPTION,
  ],
  example: '{write-bin} copy-drive-item --item-id "01BYE5RZ6QN3ZWBTUFOFD3GSPGOHDJD36K" --to-folder-id "01BYE5RZ2KXQZ7JZQCGVB2SF2KZPMYCFSP" --name "budget 2027.xlsx" --dry-run',
  bodyTemplate: "{ parentReference: { driveId: '{to-drive-id}', id: '{to-folder-id}' }, name: '{name}' }",
  effect: 'drive-write',
  undo: 'moves the copy to the recycle bin, only if its content did not change after the run',
  scopesRequired: [...DRIVE_SCOPES],
  responseShape: DRIVE_RESPONSE,
};

export { execute, meta, plan, schema };
