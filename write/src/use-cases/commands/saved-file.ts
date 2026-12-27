import { z } from 'zod';
import type { AttachmentTarget } from '@ask-marcel/office-core/domain/attachment-upload.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { Made } from './undo-make-again.ts';
import { madeOf } from './undo-make-again.ts';

/*
 * A removed attachment with its bytes, as the run journal keeps it for the
 * undo, and the request that attaches it again. Graph gives it a new id.
 */

export const savedFileSchema = z.object({ name: z.string(), contentType: z.string().optional(), contentBytes: z.string() });

export type SavedFile = z.infer<typeof savedFileSchema>;

/** Attaches the file to `target` again. */
export const attachAgain = async (graph: WriteGraph, target: AttachmentTarget, { name, contentType, contentBytes }: SavedFile): Promise<Result<Made, GraphError>> => {
  const bytes = Uint8Array.from(Buffer.from(contentBytes, 'base64'));
  const added = await graph.uploadAttachment(target, { name, bytes, ...(contentType === undefined ? {} : { contentType }) });
  return added.ok ? ok(madeOf(added.value.id)) : added;
};
