import { z } from 'zod';
import type { AttachmentTarget } from '@ask-marcel/office-core/domain/attachment-upload.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphReads, ItemIds } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { unreadable } from './todo-reader.ts';

/*
 * A draft that takes file attachments: a mail draft or a calendar draft. The
 * ops that add and remove a file run on each host. The host gives the path of
 * its attachments, its ids in the output, the guard that says that it is still
 * a draft, the kinds of its undo and the words of its refusals.
 */

/** The words of a host in the warnings and the refusals. */
export type DraftWords = {
  /** The draft, after "of": `a mail draft`. */
  readonly item: string;
  /** What Outlook sends with the attachments, at the start of a sentence: `The mail`. */
  readonly sent: string;
  /** Where an inline picture is: `the mail`. */
  readonly body: string;
  /** The refusal code of an attachment that the draft does not have. */
  readonly notFoundCode: string;
  /** The sentence that says where to get the id of an attachment. */
  readonly idHint: string;
};

export type DraftHost = {
  readonly target: AttachmentTarget;
  /** The Graph path of the attachments of the draft. */
  readonly attachments: string;
  /** The ids of the draft, in `before`, `after` and the undo data. */
  readonly ids: ItemIds;
  /** Whether the item is still a draft that a command can change: the check before a write and in an undo. */
  readonly isDraftNow: (reads: GraphReads) => Promise<Result<boolean, GraphError>>;
  /** The kind of the undo of an added attachment and of a removed file. */
  readonly undoKinds: { readonly added: string; readonly removed: string };
  readonly words: DraftWords;
};

/** An attachment as the list of the attachments of a draft gives it: no bytes, and a size larger than the file. */
export type DraftAttachment = { readonly id: GraphId; readonly name: string; readonly size: number };

const listSchema = z.object({ value: z.array(z.object({ id: graphIdSchema, name: z.string(), size: z.number() })) });

/** The attachments of the draft, with no bytes. */
export const readDraftAttachments = async (reads: GraphReads, host: DraftHost): Promise<Result<ReadonlyArray<DraftAttachment>, GraphError>> => {
  const read = await reads.get(`${host.attachments}?$select=id,name,size`);
  if (!read.ok) return read;
  const page = listSchema.safeParse(read.value);
  return page.success ? ok(page.data.value) : err(unreadable(`the attachments of ${host.words.item}`));
};
