import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphReads } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import type { DraftHost } from './draft-attachment-host.ts';
import { unreadable } from './todo-reader.ts';

/*
 * The reads of the attachment commands of a mail draft. A command changes a
 * message only while it is an unsent draft that is not in the Outbox (a draft
 * in the Outbox is on its way out). The guard reads the message before any
 * write, again just before the write, and in each undo check.
 */

/** Whether the message is an unsent draft, a message that was sent or received, or a draft in the Outbox. */
export type DraftState = 'draft' | 'not-draft' | 'outbox';

const messageSchema = z.object({ isDraft: z.boolean().optional(), parentFolderId: z.string() });
const folderSchema = z.object({ id: z.string() });

/** The path of the attachments of the message. */
export const attachmentsOf = (messageId: GraphId): string => `/me/messages/${messageId}/attachments`;

/** The state of the message: a 404 when it is not there. */
export const readDraftState = async (reads: GraphReads, messageId: GraphId): Promise<Result<DraftState, GraphError>> => {
  const read = await reads.get(`/me/messages/${messageId}?$select=isDraft,parentFolderId`);
  if (!read.ok) return read;
  const message = messageSchema.safeParse(read.value);
  if (!message.success) return err(unreadable('the message'));
  if (message.data.isDraft !== true) return ok('not-draft');
  const outbox = await reads.get('/me/mailFolders/outbox?$select=id');
  if (!outbox.ok) return outbox;
  const folder = folderSchema.safeParse(outbox.value);
  if (!folder.success) return err(unreadable('the Outbox folder'));
  return ok(folder.data.id === message.data.parentFolderId ? 'outbox' : 'draft');
};

const REFUSALS: Readonly<Record<Exclude<DraftState, 'draft'>, GraphError>> = {
  'not-draft': {
    type: 'validation_error',
    code: 'not_a_draft',
    message: '--message-id: the message is not a draft (it was sent or received). This command changes an unsent draft only.',
  },
  outbox: {
    type: 'validation_error',
    code: 'draft_in_outbox',
    message: '--message-id: the draft is in the Outbox, so Outlook sends it now. This command changes an unsent draft only.',
  },
};

/** Reads the message and refuses it when it is not an unsent draft out of the Outbox. */
export const requireDraft = async (reads: GraphReads, messageId: GraphId): Promise<Result<undefined, GraphError>> => {
  const state = await readDraftState(reads, messageId);
  if (!state.ok) return state;
  return state.value === 'draft' ? ok(undefined) : err(REFUSALS[state.value]);
};

/** Whether the message is still an unsent draft out of the Outbox: the check before a write and in an undo. */
export const isDraftNow = async (reads: GraphReads, messageId: GraphId): Promise<Result<boolean, GraphError>> => {
  const state = await readDraftState(reads, messageId);
  return state.ok ? ok(state.value === 'draft') : state;
};

/** The mail draft as a host of file attachments. */
export const mailDraftHost = (messageId: GraphId): DraftHost => ({
  target: { kind: 'mail-draft', messageId },
  attachments: attachmentsOf(messageId),
  ids: { messageId },
  isDraftNow: async (reads) => isDraftNow(reads, messageId),
  undoKinds: { added: 'delete-draft-attachment', removed: 'reattach-draft-file' },
  words: {
    item: 'a mail draft',
    sent: 'The mail',
    body: 'the mail',
    notFoundCode: 'mail_attachment_not_found',
    idHint: 'list-mail-attachments gives the id of each attachment of a message.',
  },
});
