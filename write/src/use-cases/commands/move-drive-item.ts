import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { DriveObjectId } from '../../domain/drive-names.ts';
import { parseDriveItemName, parseDriveObjectId } from '../../domain/drive-names.ts';
import type { DriveItem, DriveRef } from './drive-items.ts';
import {
  DRIVE_ID_OPTION,
  DRIVE_RESPONSE,
  DRIVE_SCOPES,
  driveItemOf,
  folderPath,
  freeChildPath,
  ITEM_ID_OPTION,
  itemPath,
  parentIdOf,
  parseDriveRef,
  passOverPlan,
  readDriveItem,
  readFolder,
  readItemNotRoot,
  childFreeFor,
} from './drive-items.ts';
import { createExecute, parseParams } from './mail-state-command.ts';
import type { TodoOp } from './todo-batch.ts';
import { outcomeOf, todoPlan } from './todo-batch.ts';

/*
 * Moves a file or a folder to another folder of the same drive (Graph does not
 * move an item to another drive: copy it). A folder that has an item of the
 * same name is refused. The undo moves the item back while it is in the
 * folder of the run with its name.
 */

const schema = z.object({ itemId: z.string(), toFolderId: z.string(), driveId: z.string().min(1).optional() });

type Move = {
  readonly drive: DriveRef;
  readonly item: DriveItem;
  readonly fromId: string;
  readonly to: DriveItem;
  readonly target: string;
  readonly child: string;
  readonly before: Record<string, string>;
};

const moveOp = (spec: Move): TodoOp => ({
  change: { action: 'move-drive-item', target: spec.target, before: spec.before },
  recheck: async (reads) => {
    const now = await readDriveItem(reads, spec.target);
    if (!now.ok) return now;
    if (now.value.name !== spec.item.name || parentIdOf(now.value) !== parentIdOf(spec.item)) return ok(false);
    return childFreeFor(reads, spec.child, undefined);
  },
  write: async (graph) => {
    const patched = await graph.patch(spec.target, { parentReference: { id: spec.to.id } });
    const item = patched.ok ? driveItemOf(patched.value) : patched;
    if (!item.ok) return outcomeOf(item);
    const after = { itemId: item.value.id, folderId: spec.to.id };
    const undo = { kind: 'move-drive-item-back', data: { drive: spec.drive, itemId: item.value.id, name: item.value.name, folderId: spec.to.id, fromId: spec.fromId } };
    return outcomeOf(ok({ action: 'move-drive-item', target: spec.target, before: spec.before, after, undo }));
  },
});

type Input = { readonly drive: DriveRef; readonly itemId: DriveObjectId; readonly toId: DriveObjectId };

const inputOf = (params: Record<string, string>): Result<Input, GraphError> => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const drive = parseDriveRef(parsed.value.driveId);
  if (!drive.ok) return drive;
  const itemId = parseDriveObjectId(parsed.value.itemId, '--item-id');
  if (!itemId.ok) return itemId;
  const toId = parseDriveObjectId(parsed.value.toFolderId, '--to-folder-id');
  return toId.ok ? ok({ drive: drive.value, itemId: itemId.value, toId: toId.value }) : toId;
};

const NAME_HELD = 'Rename one of the two items first, or give another --to-folder-id.';

const plan: PlanWrite = async (reads, params) => {
  const input = inputOf(params);
  if (!input.ok) return input;
  const { drive } = input.value;
  const target = itemPath(drive, input.value.itemId);
  const item = await readItemNotRoot(reads, target);
  if (!item.ok) return item;
  const toPath = itemPath(drive, input.value.toId);
  const to = await readFolder(reads, toPath, '--to-folder-id');
  if (!to.ok) return to;
  if (parentIdOf(item.value) === to.value.id) return ok(passOverPlan(target, item.value, 'The item is in that folder already.'));
  const name = parseDriveItemName(item.value.name, '--item-id');
  if (!name.ok) return name;
  const child = await freeChildPath(reads, { path: toPath, name: to.value.name }, name.value, undefined, NAME_HELD);
  if (!child.ok) return child;
  const from = await readDriveItem(reads, folderPath(drive, parentIdOf(item.value)));
  if (!from.ok) return from;
  const before = { itemId: item.value.id, name: item.value.name, fromId: from.value.id, from: from.value.name, toId: to.value.id, to: to.value.name };
  return ok(todoPlan({ ops: [moveOp({ drive, item: item.value, fromId: from.value.id, to: to.value, target, child: child.value, before })] }));
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary:
    'Move a file or a folder to another folder of the same drive (OneDrive or a drive you can write). A folder that has an item of the same name is refused. The undo moves the item back while it is in that folder with its name.',
  category: 'drive',
  graphMethod: 'PATCH',
  graphPathTemplate: '/me/drive/items/{item-id}, or /drives/{drive-id}/items/{item-id}',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/driveitem-move',
  options: [
    ITEM_ID_OPTION,
    {
      name: 'to-folder-id',
      key: 'toFolderId',
      required: true,
      description:
        'The id of the folder that gets the item, in the same drive, as list-folder-files or get-drive-item return it. To put an item in another drive, copy it with copy-drive-item.',
      argumentHint: { kind: 'idOrName' },
    },
    DRIVE_ID_OPTION,
  ],
  example: '{write-bin} move-drive-item --item-id "01BYE5RZ6QN3ZWBTUFOFD3GSPGOHDJD36K" --to-folder-id "01BYE5RZ2KXQZ7JZQCGVB2SF2KZPMYCFSP" --dry-run',
  bodyTemplate: "{ parentReference: { id: '{to-folder-id}' } }",
  effect: 'drive-write',
  undo: 'moves the item back to its old folder, only while it is in the new folder with its name',
  scopesRequired: [...DRIVE_SCOPES],
  responseShape: DRIVE_RESPONSE,
};

export { execute, meta, plan, schema };
