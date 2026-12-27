import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoCheck, UndoHandler, UndoHandlers } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { GraphReads } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import type { DraftHost } from './draft-attachment-host.ts';
import { mailDraftHost } from './mail-draft-reader.ts';
import type { SavedFile } from './saved-file.ts';
import { attachAgain, savedFileSchema } from './saved-file.ts';
import { checkRead, createTodoUndoHandler, notThere } from './todo-undo-handler.ts';
import type { LostThing } from './undo-make-again.ts';
import { makeAgain, TAKE_AWAY } from './undo-make-again.ts';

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
export type RemovedFile = { readonly host: DraftHost; readonly file: SavedFile };

const nameSchema = z.object({ name: z.string() });

// `changed` when the item is no longer a draft, else the outcome of `then`.
const whileDraft = async (reads: GraphReads, host: DraftHost, then: () => Promise<Result<UndoCheck, GraphError>>): Promise<Result<UndoCheck, GraphError>> => {
  const draft = await host.isDraftNow(reads);
  if (!draft.ok) return notThere(draft.error);
  return draft.value ? then() : ok('changed');
};

const lostFile = (graph: WriteGraph, { host, file }: RemovedFile): LostThing => ({
  noun: 'file',
  place: `${host.words.item} (${Object.values(host.ids).join(', ')})`,
  ifOther: TAKE_AWAY,
  pathOf: (id) => `${host.attachments}/${id}?$select=name`,
  listed: { path: `${host.attachments}?$select=id,name,lastModifiedDateTime`, items: 'attachments', of: host.words.item, same: (one) => one['name'] === file.name },
  make: async () => attachAgain(graph, host.target, file),
});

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
    async (graph, data, progress) => {
      const made = await makeAgain(graph, lostFile(graph, data), progress);
      if (!made.ok) return made;
      return ok(made.value.id === undefined ? {} : { now: { ...data.host.ids, attachmentId: made.value.id } });
    }
  ),
];

const [deleteMailAttachment, reattachMailFile] = draftAttachmentUndoHandlers(
  z.object({ messageId: graphIdSchema, attachmentId: graphIdSchema, name: z.string() }).transform(({ messageId, ...rest }) => ({ host: mailDraftHost(messageId), ...rest })),
  z.object({ messageId: graphIdSchema, file: savedFileSchema }).transform(({ messageId, file }) => ({ host: mailDraftHost(messageId), file }))
);

/** The handler of each kind of undo of the attachment commands of a mail draft. */
export const DRAFT_ATTACHMENT_UNDO_HANDLERS: UndoHandlers = { 'delete-draft-attachment': deleteMailAttachment, 'reattach-draft-file': reattachMailFile };
