import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoHandlers } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { GraphReads } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { eventPath, isNotDraft, readDraft } from './calendar-draft-reader.ts';
import type { DraftHost } from './draft-attachment-host.ts';
import { draftAttachmentUndoHandlers } from './mail-attachment-undo.ts';
import { savedFileSchema } from './saved-file.ts';

/*
 * The calendar draft as a host of file attachments. A file on the master of
 * a series is on each date of the series. The guard is the guard of the
 * calendar draft commands: an event that lost the mark or the prefix, or got
 * attendees, is no longer a draft, so no command and no undo changes its files.
 */

// Whether the event is still a calendar draft. A refusal of the guard says no; another error is the error.
const isCalendarDraftNow = async (reads: GraphReads, eventId: GraphId): Promise<Result<boolean, GraphError>> => {
  const read = await readDraft(reads, eventId);
  if (read.ok) return ok(true);
  return isNotDraft(read.error) ? ok(false) : read;
};

/** The calendar draft `eventId` as a host of file attachments. */
export const calendarDraftHost = (eventId: GraphId): DraftHost => ({
  target: { kind: 'calendar-draft', eventId },
  attachments: `${eventPath(eventId)}/attachments`,
  ids: { eventId },
  isDraftNow: async (reads) => isCalendarDraftNow(reads, eventId),
  undoKinds: { added: 'delete-calendar-draft-attachment', removed: 'reattach-calendar-draft-file' },
  words: {
    item: 'a calendar draft',
    sent: 'An invitation of the event',
    body: 'the event',
    notFoundCode: 'calendar_attachment_not_found',
    idHint: 'list-calendar-event-attachments gives the id of each attachment of an event.',
  },
});

const [deleteAttachment, reattachFile] = draftAttachmentUndoHandlers(
  z.object({ eventId: graphIdSchema, attachmentId: graphIdSchema, name: z.string() }).transform(({ eventId, ...rest }) => ({ host: calendarDraftHost(eventId), ...rest })),
  z.object({ eventId: graphIdSchema, file: savedFileSchema }).transform(({ eventId, file }) => ({ host: calendarDraftHost(eventId), file }))
);

/** The handler of each kind of undo of the attachment commands of a calendar draft. */
export const CALENDAR_ATTACHMENT_UNDO_HANDLERS: UndoHandlers = { 'delete-calendar-draft-attachment': deleteAttachment, 'reattach-calendar-draft-file': reattachFile };
