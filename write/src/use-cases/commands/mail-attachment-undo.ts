import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoCheck, UndoHandler, UndoHandlers } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { GraphReads } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import type { DraftHost } from './draft-attachment-host.ts';
import { mailDraftHost } from './mail-draft-reader.ts';
import { checkRead, createTodoUndoHandler, notThere } from './todo-undo-handler.ts';

/*
 * The undo of the attachment commands of a draft (a mail draft or a calendar
 * draft). Each undo runs only while the item is still a draft. The undo of an
 * added attachment removes it, only if it is still there with its name. The
 * undo of a removed attachment attaches the file again from the bytes that the
 * run journal keeps: Graph gives the new attachment a new id.
 */

/** The undo data of an added attachment, with the host that the ids of the journal name. */
export type AddedFile = { readonly host: DraftHost; readonly attachmentId: GraphId; readonly name: string };

/** The undo data of a removed file, with the host that the ids of the journal name. */
export type RemovedFile = { readonly host: DraftHost; readonly file: { readonly name: string; readonly contentType?: string | undefined; readonly contentBytes: string } };

/** The file that the run journal keeps for the undo of a remove. */
export const savedFileSchema = z.object({ name: z.string(), contentType: z.string().optional(), contentBytes: z.string() });

const nameSchema = z.object({ name: z.string() });

// `changed` when the item is no longer a draft, else the outcome of `then`.
const whileDraft = async (reads: GraphReads, host: DraftHost, then: () => Promise<Result<UndoCheck, GraphError>>): Promise<Result<UndoCheck, GraphError>> => {
  const draft = await host.isDraftNow(reads);
  if (!draft.ok) return notThere(draft.error);
  return draft.value ? then() : ok('changed');
};

/** The two undo handlers of the attachments of a host. Each schema reads the journal data and gives the host of its ids. */
export const draftAttachmentUndoHandlers = (added: z.ZodType<AddedFile>, removed: z.ZodType<RemovedFile>): readonly [UndoHandler, UndoHandler] => [
  createTodoUndoHandler(
    added,
    async (reads, data) =>
      whileDraft(reads, data.host, async () =>
        checkRead(await reads.get(`${data.host.attachments}/${data.attachmentId}?$select=name`), (attachment) => nameSchema.safeParse(attachment).data?.name === data.name)
      ),
    async (graph, data) => graph.delete(`${data.host.attachments}/${data.attachmentId}`)
  ),
  createTodoUndoHandler(
    removed,
    async (reads, data) => whileDraft(reads, data.host, async () => ok('ready')),
    async (graph, data) => {
      const { name, contentType, contentBytes } = data.file;
      const bytes = Uint8Array.from(Buffer.from(contentBytes, 'base64'));
      const added = await graph.uploadAttachment(data.host.target, { name, bytes, ...(contentType === undefined ? {} : { contentType }) });
      if (!added.ok) return added;
      return ok(added.value.id === undefined ? {} : { now: { ...data.host.ids, attachmentId: added.value.id } });
    }
  ),
];

const [deleteMailAttachment, reattachMailFile] = draftAttachmentUndoHandlers(
  z.object({ messageId: graphIdSchema, attachmentId: graphIdSchema, name: z.string() }).transform(({ messageId, ...rest }) => ({ host: mailDraftHost(messageId), ...rest })),
  z.object({ messageId: graphIdSchema, file: savedFileSchema }).transform(({ messageId, file }) => ({ host: mailDraftHost(messageId), file }))
);

/** The handler of each kind of undo of the attachment commands of a mail draft. */
export const DRAFT_ATTACHMENT_UNDO_HANDLERS: UndoHandlers = { 'delete-draft-attachment': deleteMailAttachment, 'reattach-draft-file': reattachMailFile };
