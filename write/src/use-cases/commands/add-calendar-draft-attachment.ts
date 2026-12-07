import { z } from 'zod';
import { ATTACHMENT_MAX_BYTES } from '@ask-marcel/office-core/domain/attachment-upload.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { WriteCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { readLocalFile } from '@ask-marcel/office-core/use-cases/commands/read-local-file.ts';
import type { PlanWrite } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import { contentTypeOf } from '../../domain/attachment-content-type.ts';
import { parseGraphId } from '../../domain/graph-id.ts';
import { calendarDraftHost } from './calendar-draft-attachments.ts';
import { readDraft } from './calendar-draft-reader.ts';
import { CALENDAR_ATTACHMENT_RESPONSE, EVENT_ID_OPTION } from './calendar-draft-texts.ts';
import { readDraftAttachments } from './draft-attachment-host.ts';
import { addDraftFileOp, attachWarning } from './mail-attachment-add.ts';
import { createExecute, parseParams } from './mail-state-command.ts';
import { todoPlan } from './todo-batch.ts';

/*
 * Attaches a local file to a calendar draft that create-calendar-draft made,
 * up to 150 MB. A file under 3 MB goes in one POST, a larger one through an
 * upload session (core attachment-upload.ts). The plan reads the file and the
 * event first, so a dry-run refuses a missing file and an event that is not a
 * calendar draft. A file on the master of a series is on each date.
 */

const schema = z.object({ eventId: z.string().min(1), file: z.string().min(1) });

const plan: PlanWrite = async (reads, params, files) => {
  const parsed = parseParams(schema, params);
  if (!parsed.ok) return parsed;
  const eventId = parseGraphId(parsed.value.eventId, '--event-id');
  if (!eventId.ok) return eventId;
  const read = await readLocalFile(files, parsed.value.file, ATTACHMENT_MAX_BYTES['calendar-draft']);
  if (!read.ok) return read;
  if (read.value.bytes.byteLength === 0) {
    return err({ type: 'validation_error', code: 'attachment_file_empty', message: `${parsed.value.file} is empty. Graph does not attach an empty file.` });
  }
  const draft = await readDraft(reads, eventId.value);
  if (!draft.ok) return draft;
  const host = calendarDraftHost(eventId.value);
  const attachments = await readDraftAttachments(reads, host);
  if (!attachments.ok) return attachments;
  const file = { ...read.value, contentType: contentTypeOf(read.value.name) };
  const warning = attachWarning(host, file, attachments.value);
  const shown = { eventId: eventId.value, file: file.name, size: String(file.bytes.byteLength), contentType: file.contentType, ...(warning === undefined ? {} : { warning }) };
  return ok(todoPlan({ ops: [addDraftFileOp(host, file, shown, attachments.value)] }));
};

const execute = createExecute(plan);

const meta: WriteCommandMeta = {
  summary:
    'Attach a local file to a DRAFT event that create-calendar-draft made, up to 150 MB. A file of 3 MB or more goes through an upload session. A file on a series is on each date of the series. An event that is not a calendar draft (no mark of this CLI, attendees, another organizer, no prefix "[DRAFT] ", or one date of a series) is refused before any write. The dry-run warns of a name that the event has already, and of files above 25 MB. No invitation is sent.',
  category: 'calendar',
  graphMethod: 'POST',
  graphPathTemplate: '/me/events/{event-id}/attachments (or attachments/createUploadSession for 3 MB or more)',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/event-post-attachments',
  options: [
    EVENT_ID_OPTION,
    {
      name: 'file',
      key: 'file',
      required: true,
      description:
        'The local file to attach, at most 150 MB, not empty. A relative path starts from the folder the CLI runs in. The attachment has the name of the file, and the content type of its extension (application/octet-stream for an extension that the CLI does not know).',
    },
  ],
  example: '{write-bin} add-calendar-draft-attachment --event-id "AAMkAD..." --file ./agenda.pdf --dry-run',
  bodyTemplate:
    "{ '@odata.type': '#microsoft.graph.fileAttachment', name: '<the name of {file}>', contentType: '<the type of its extension>', contentBytes: '<the bytes of {file}, base64>' }",
  effect: 'calendar-draft',
  undo: 'removes the attachment, only if the event is still a calendar draft and still has the attachment with its name',
  scopesRequired: ['Calendars.ReadWrite'],
  responseShape: CALENDAR_ATTACHMENT_RESPONSE,
};

export { execute, meta, plan, schema };
