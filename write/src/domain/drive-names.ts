import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The id of a drive or of a drive item, and the name of a drive item, as they
 * go into a Graph path (hard rule 12). A business drive id starts with `b!`
 * and a personal item id has a `!`, so `!` passes with the letters, digits,
 * `_`, `-` and `=`: no `/`, `?`, `#`, `%` or space can change the path. A name
 * is encoded before it goes into a path, and OneDrive refuses the characters
 * that `BAD_NAME` holds.
 */

export type DriveObjectId = string & { readonly __brand: 'DriveObjectId' };

export type DriveItemName = string & { readonly __brand: 'DriveItemName' };

const DRIVE_OBJECT_ID = /^[\w!=-]{1,512}$/;

const BAD_NAME = /["*:<>?/\\|]/;

const refused = (code: string, message: string): Result<never, GraphError> => err({ type: 'validation_error', code, message });

/** Checks the id of a drive or of a drive item from a param. `what` names it in the refusal, for example `--drive-id`. */
export const parseDriveObjectId = (raw: string, what: string): Result<DriveObjectId, GraphError> =>
  DRIVE_OBJECT_ID.test(raw)
    ? ok(raw as DriveObjectId)
    : refused(
        'invalid_id',
        `${what}: "${raw.slice(0, 40)}" is not the id of a drive or of a drive item. Such an id has only letters, digits, "_", "-", "=" and "!", as list-drives, list-folder-files and get-drive-item return it.`
      );

/** The id check as a zod schema, for the ids of the run journal (a file that a person can edit). */
export const driveObjectIdSchema = z
  .string()
  .regex(DRIVE_OBJECT_ID)
  .transform((value) => value as DriveObjectId);

/** Checks the name of a file or a folder. `what` names it in the refusal, for example `--name`. */
export const parseDriveItemName = (raw: string, what: string): Result<DriveItemName, GraphError> => {
  if (raw.length === 0 || raw.length > 255 || BAD_NAME.test(raw) || raw.trim() !== raw || raw.endsWith('.'))
    return refused(
      'drive_name_invalid',
      `${what}: OneDrive cannot keep an item of the name "${raw.slice(0, 40)}". Use a name of 1 to 255 characters, with no " * : < > ? / \\ |, no space at the start or the end, and no "." at the end.`
    );
  return ok(raw as DriveItemName);
};
