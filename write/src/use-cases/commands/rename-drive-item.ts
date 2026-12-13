import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { DriveItemName, DriveObjectId } from '../../domain/drive-names.ts';
import { parseDriveItemName, parseDriveObjectId } from '../../domain/drive-names.ts';
import type { DriveItem, DriveRef } from './drive-items.ts';
import {
  childFreeFor,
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
  readItemNotRoot,
} from './drive-items.ts';
import { createExecute, parseParams } from './mail-state-command.ts';
import type { TodoOp } from './todo-batch.ts';
import { outcomeOf, todoPlan } from './todo-batch.ts';

/*
 * Gives a file or a folder of a drive a new name, in its folder. A name that
 * another item of the folder has is refused (a change of case of the same
 * name is accepted). The undo gives the item its old name back while it has
 * the name of the run.
 */

const schema = z.object({ itemId: z.string(), name: z.string(), driveId: z.string().min(1).optional() });

type Rename = {
  readonly drive: DriveRef;
  readonly item: DriveItem;
  readonly target: string;
  readonly child: string;
  readonly before: Record<string, string>;
};

const renameOp = (spec: Rename, name: string): TodoOp => ({
  change: { action: 'rename-drive-item', target: spec.target, before: spec.before },
  recheck: async (reads) => {
    const now = await readDriveItem(reads, spec.target);
    if (!now.ok) return now;
    if (now.value.name !== spec.item.name || parentIdOf(now.value) !== parentIdOf(spec.item)) return ok(false);
    return childFreeFor(reads, spec.child, spec.item.id);
  },
  write: async (graph) => {
    const patched = await graph.patch(spec.target, { name });
    const item = patched.ok ? driveItemOf(patched.value) : patched;
    if (!item.ok) return outcomeOf(item);
    const after = { itemId: item.value.id, name: item.value.name };
    const undo = { kind: 'rename-drive-item-back', data: { drive: spec.drive, itemId: item.value.id, name: item.value.name, oldName: spec.item.name } };
    return outcomeOf(ok({ action: 'rename-drive-item', target: spec.target, before: spec.before, after, undo }));
  },
});

type Input = { readonly drive: DriveRef; readonly itemId: DriveObjectId; readonly name: DriveItemName };

const inputOf = (params: Record<string, string>): Result<Input, GraphError> => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const drive = parseDriveRef(parsed.value.driveId);
  if (!drive.ok) return drive;
  const itemId = parseDriveObjectId(parsed.value.itemId, '--item-id');
  if (!itemId.ok) return itemId;
  const name = parseDriveItemName(parsed.value.name, '--name');
  return name.ok ? ok({ drive: drive.value, itemId: itemId.value, name: name.value }) : name;
};

const plan: PlanWrite = async (reads, params) => {
  const input = inputOf(params);
  if (!input.ok) return input;
  const { drive, name } = input.value;
  const target = itemPath(drive, input.value.itemId);
  const item = await readItemNotRoot(reads, target);
  if (!item.ok) return item;
  if (item.value.name === name) return ok(passOverPlan(target, item.value, 'The item has this name already.'));
  const parentPath = folderPath(drive, parentIdOf(item.value));
  const parent = await readDriveItem(reads, parentPath);
  if (!parent.ok) return parent;
  const child = await freeChildPath(reads, { path: parentPath, name: parent.value.name }, name, item.value.id, 'Give another --name.');
  if (!child.ok) return child;
  const before = { itemId: item.value.id, name: item.value.name, parentId: parent.value.id, parent: parent.value.name, newName: name };
  return ok(todoPlan({ ops: [renameOp({ drive, item: item.value, target, child: child.value, before }, name)] }));
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary:
    'Give a file or a folder of OneDrive or of a drive you can write a new name, in its folder. A name that another item of the folder has is refused. The undo gives the item its old name back while it has the new name.',
  category: 'drive',
  graphMethod: 'PATCH',
  graphPathTemplate: '/me/drive/items/{item-id}, or /drives/{drive-id}/items/{item-id}',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/driveitem-update',
  options: [ITEM_ID_OPTION, { name: 'name', key: 'name', required: true, description: 'The new name, 1 to 255 characters, with no " * : < > ? / \\ |.' }, DRIVE_ID_OPTION],
  example: '{write-bin} rename-drive-item --item-id "01BYE5RZ6QN3ZWBTUFOFD3GSPGOHDJD36K" --name "minutes.docx" --dry-run',
  bodyTemplate: "{ name: '{name}' }",
  effect: 'drive-write',
  undo: 'gives the item its old name back, only while it has the new name',
  scopesRequired: [...DRIVE_SCOPES],
  responseShape: DRIVE_RESPONSE,
};

export { execute, meta, plan, schema };
