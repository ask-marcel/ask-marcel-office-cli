import { z } from 'zod';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import type { PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import { parseGraphId } from '../../domain/graph-id.ts';
import { calendarDraftHost } from './calendar-draft-attachments.ts';
import { readDraft } from './calendar-draft-reader.ts';
import { CALENDAR_ATTACHMENT_RESPONSE, EVENT_ID_OPTION } from './calendar-draft-texts.ts';
import { readRemovableFile, removeDraftFileOp, UNDO_FILE_MAX_BYTES } from './mail-attachment-remove.ts';
import { createExecute, parseParams } from './mail-state-command.ts';
import { todoPlan } from './todo-batch.ts';

/*
 * Removes one file attachment of a calendar draft. Before the delete, the run
 * reads the bytes of the file, and the run journal keeps them, so the undo
 * can attach the file again. The plan refuses an attachment that the undo
 * cannot make again: an attached item, a link, a picture in the body of the
 * event, or a file above the limit of the journal.
 */

const schema = z.object({ eventId: z.string().min(1), attachmentId: z.string().min(1) });

const plan: PlanWrite = async (reads, params) => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const eventId = parseGraphId(parsed.value.eventId, '--event-id');
  if (!eventId.ok) return eventId;
  const attachmentId = parseGraphId(parsed.value.attachmentId, '--attachment-id');
  if (!attachmentId.ok) return attachmentId;
  const draft = await readDraft(reads, eventId.value);
  if (!draft.ok) return draft;
  const host = calendarDraftHost(eventId.value);
  const file = await readRemovableFile(reads, host, attachmentId.value);
  if (!file.ok) return file;
  return ok(todoPlan({ ops: [removeDraftFileOp(host, file.value)] }));
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary: `Remove one file attachment of a DRAFT event that create-calendar-draft made. The run journal keeps the bytes of the file (in ~/.ask-marcel/runs, for 30 days), so its undo can attach the file again. An event that is not a calendar draft, an attached item, a link, a picture in the body and a file above ${UNDO_FILE_MAX_BYTES} bytes are refused before any write. Over MCP it runs on run-destructive-command.`,
  category: 'calendar',
  graphMethod: 'DELETE',
  graphPathTemplate: '/me/events/{event-id}/attachments/{attachment-id}',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/attachment-delete',
  options: [
    EVENT_ID_OPTION,
    {
      name: 'attachment-id',
      key: 'attachmentId',
      required: true,
      description: 'The id of the attachment, as list-calendar-event-attachments returns it.',
      argumentHint: { kind: 'idOrName' },
    },
  ],
  example: '{write-bin} remove-calendar-draft-attachment --event-id "AAMkAD..." --attachment-id "AAMkAD..." --dry-run',
  effect: 'delete',
  undo: 'attaches the file again from the bytes in the run journal, only if the event is still a calendar draft. It is a new attachment with a new id',
  scopesRequired: ['Calendars.ReadWrite'],
  responseShape: CALENDAR_ATTACHMENT_RESPONSE,
};

export { execute, meta, plan, schema };
