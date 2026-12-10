import { z } from 'zod';
import type { UndoHandlers } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { driveObjectIdSchema } from '../../domain/drive-names.ts';
import { driveRefSchema, itemPath, readDriveItem } from './drive-items.ts';
import { checkRead, createTodoUndoHandler } from './todo-undo-handler.ts';

/*
 * The undo of the OneDrive commands. Each undo reads the item first and acts
 * only if nobody changed it after the run: a new file goes to the recycle bin
 * if its content (its cTag) is the same, a replaced file gets its previous
 * version back on the same condition, and a new folder goes to the recycle bin
 * while it is empty and has its name.
 */

const fileSchema = z.object({ drive: driveRefSchema, itemId: driveObjectIdSchema, cTag: z.string() });

const versionSchema = fileSchema.extend({ versionId: z.string().regex(/^[\w.-]{1,64}$/) });

const folderSchema = z.object({ drive: driveRefSchema, itemId: driveObjectIdSchema, name: z.string() });

export const DRIVE_UNDO_HANDLERS: UndoHandlers = {
  'delete-uploaded-drive-file': createTodoUndoHandler(
    fileSchema,
    async (reads, data) => checkRead(await readDriveItem(reads, itemPath(data.drive, data.itemId)), (item) => item.cTag === data.cTag),
    async (graph, data) => graph.delete(itemPath(data.drive, data.itemId))
  ),
  'restore-drive-file-version': createTodoUndoHandler(
    versionSchema,
    async (reads, data) => checkRead(await readDriveItem(reads, itemPath(data.drive, data.itemId)), (item) => item.cTag === data.cTag),
    async (graph, data) => graph.post(`${itemPath(data.drive, data.itemId)}/versions/${data.versionId}/restoreVersion`, {})
  ),
  'delete-created-drive-folder': createTodoUndoHandler(
    folderSchema,
    async (reads, data) => checkRead(await readDriveItem(reads, itemPath(data.drive, data.itemId)), (item) => item.name === data.name && item.folder?.childCount === 0),
    async (graph, data) => graph.delete(itemPath(data.drive, data.itemId))
  ),
};
