import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { CommandOptionMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { GraphReads, WritePlan } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { DriveItemName, DriveObjectId } from '../../domain/drive-names.ts';
import { driveObjectIdSchema, parseDriveObjectId } from '../../domain/drive-names.ts';
import { isNotThere } from './mail-folder-reader.ts';
import { refused } from './planner-reader.ts';
import { todoPlan } from './todo-batch.ts';
import { unreadable } from './todo-reader.ts';

/*
 * What the OneDrive commands share: the drive (`me` for the OneDrive of the
 * user, else the id of a drive the user can write), the paths of its items,
 * the read of an item, and the options and the output text.
 */

/** The OneDrive of the user, or a drive of the id. */
export type DriveRef = 'me' | DriveObjectId;

// `me` has the form of an id too, so the one check takes both.
export const driveRefSchema = driveObjectIdSchema;

/** The drive of `--drive-id`: the OneDrive of the user when it is absent. */
export const parseDriveRef = (raw: string | undefined): Result<DriveRef, GraphError> => (raw === undefined ? ok('me') : parseDriveObjectId(raw, '--drive-id'));

/** The item id of an option, or undefined when the option is absent. */
export const parseOptionalItemId = (raw: string | undefined, what: string): Result<DriveObjectId | undefined, GraphError> =>
  raw === undefined ? ok(undefined) : parseDriveObjectId(raw, what);

const drivePath = (drive: DriveRef): string => (drive === 'me' ? '/me/drive' : `/drives/${drive}`);

/** The path of the item, or of the root of the drive when there is no item id. */
export const folderPath = (drive: DriveRef, folderId: DriveObjectId | undefined): string =>
  folderId === undefined ? `${drivePath(drive)}/root` : `${drivePath(drive)}/items/${folderId}`;

export const itemPath = (drive: DriveRef, itemId: DriveObjectId): string => `${drivePath(drive)}/items/${itemId}`;

/** The path of the child `name` of the folder at `folder`. */
export const childPath = (folder: string, name: DriveItemName): string => `${folder}:/${encodeURIComponent(name)}`;

const itemSchema = z
  .object({
    id: driveObjectIdSchema,
    name: z.string(),
    cTag: z.string().optional(),
    webUrl: z.string().optional(),
    size: z.number().optional(),
    folder: z.object({ childCount: z.number() }).loose().optional(),
    root: z.object({}).loose().optional(),
    parentReference: z.object({ driveId: driveObjectIdSchema.optional(), id: driveObjectIdSchema.optional() }).loose().optional(),
  })
  .loose();

export type DriveItem = z.infer<typeof itemSchema>;

/** The item of a Graph answer, or the refusal of an answer of another shape. */
export const driveItemOf = (value: unknown): Result<DriveItem, GraphError> => {
  const parsed = itemSchema.safeParse(value);
  return parsed.success ? ok(parsed.data) : err(unreadable('a drive item'));
};

export const readDriveItem = async (reads: GraphReads, path: string): Promise<Result<DriveItem, GraphError>> => {
  const read = await reads.get(path);
  return read.ok ? driveItemOf(read.value) : read;
};

/** The folder at `path`, or the refusal of an item that is not a folder. */
export const readFolder = async (reads: GraphReads, path: string, what: string): Promise<Result<DriveItem, GraphError>> => {
  const folder = await readDriveItem(reads, path);
  if (!folder.ok || folder.value.folder !== undefined) return folder;
  return err({ type: 'validation_error', code: 'drive_item_not_a_folder', message: `${what}: the item "${folder.value.name}" is a file, not a folder. Give the id of a folder.` });
};

/** The item of `--item-id`, or the refusal of the root folder of the drive, which no command renames, moves or copies. */
export const readItemNotRoot = async (reads: GraphReads, path: string): Promise<Result<DriveItem, GraphError>> => {
  const item = await readDriveItem(reads, path);
  if (!item.ok || item.value.root === undefined) return item;
  return err({
    type: 'validation_error',
    code: 'drive_item_is_root',
    message: '--item-id: this is the root folder of the drive. Give the id of a file or of a folder in the drive.',
  });
};

/** The id of the folder of the item: the root has none. */
export const parentIdOf = (item: DriveItem): DriveObjectId | undefined => item.parentReference?.id;

export const ITEM_ID_OPTION: CommandOptionMeta = {
  name: 'item-id',
  key: 'itemId',
  required: true,
  description: 'The id of the file or of the folder, as list-folder-files, search-drive or get-drive-item return it.',
  argumentHint: { kind: 'idOrName' },
};

/** The child of that path, or undefined when the folder has no item of that name. */
export const readChild = async (reads: GraphReads, path: string): Promise<Result<DriveItem | undefined, GraphError>> => {
  const read = await readDriveItem(reads, path);
  if (read.ok) return read;
  return isNotThere(read.error) ? ok(undefined) : read;
};

/** The path of the child `name` of the folder, or the refusal when another item than `self` has that name in it. */
export const freeChildPath = async (
  reads: GraphReads,
  folder: { readonly path: string; readonly name: string },
  name: DriveItemName,
  self: string | undefined,
  hint: string
): Promise<Result<string, GraphError>> => {
  const child = childPath(folder.path, name);
  const holder = await readChild(reads, child);
  if (!holder.ok) return holder;
  if (holder.value === undefined || holder.value.id === self) return ok(child);
  return refused('drive_name_exists', `The folder "${folder.name}" has an item named "${holder.value.name}". ${hint}`);
};

/** Whether the child of that path is still absent, or is still `self`. */
export const childFreeFor = async (reads: GraphReads, path: string, self: string | undefined): Promise<Result<boolean, GraphError>> => {
  const now = await readChild(reads, path);
  return now.ok ? ok(now.value === undefined || now.value.id === self) : now;
};

/** Whether the item still has the name and the folder that the plan read, and the name at `child` is still free for it. */
export const unchangedAndFree = async (reads: GraphReads, target: string, item: DriveItem, child: string, self: string | undefined): Promise<Result<boolean, GraphError>> => {
  const now = await readDriveItem(reads, target);
  if (!now.ok) return now;
  if (now.value.name !== item.name || parentIdOf(now.value) !== parentIdOf(item)) return ok(false);
  return childFreeFor(reads, child, self);
};

/** A plan that passes over the item, for the reason given. */
export const passOverPlan = (target: string, item: DriveItem, reason: string): WritePlan =>
  todoPlan({ ops: [], skipped: [{ target, before: { itemId: item.id, name: item.name }, reason }] });

/** Whether the child of that path is as the plan read it: there with the same cTag (a new item has a new cTag), or still absent. */
export const sameChild = async (reads: GraphReads, path: string, planned: DriveItem | undefined): Promise<Result<boolean, GraphError>> => {
  const now = await readChild(reads, path);
  return now.ok ? ok(now.value?.cTag === planned?.cTag) : now;
};

export const DRIVE_ID_OPTION: CommandOptionMeta = {
  name: 'drive-id',
  key: 'driveId',
  required: false,
  description:
    'The id of the drive, as list-drives, list-accessible-drives or get-drive-item return it. The default is your OneDrive. A drive of a team or a SharePoint site is shared with other persons: a change there is a change for them too.',
};

export const DRIVE_SCOPES: ReadonlyArray<string> = ['Files.ReadWrite.All'];

export const DRIVE_RESPONSE =
  '`{ done, skipped: [{ target, before, reason }], failed: [{ target, before, reason }], runId, changes: [{ action, target, before, after }] }`. `before` has the ids and the names before the change, and `after` the id of the item after it. An item that changed between the plan and the write is in `skipped`; a write that OneDrive refused is in `failed`. With --dry-run: `{ dryRun: true, changes, skipped }`, and nothing changes.';
