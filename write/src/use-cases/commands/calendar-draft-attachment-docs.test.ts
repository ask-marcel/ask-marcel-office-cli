import { describe, expect, it } from 'bun:test';
import { meta as addMeta } from './add-calendar-draft-attachment.ts';
import { EVENT_ID_OPTION } from './calendar-draft-texts.ts';
import { meta as removeMeta } from './remove-calendar-draft-attachment.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * The docs of the two attachment commands of a calendar draft, as the help,
 * the docs pages and the MCP tools show them: the Graph path, the effect,
 * what the undo does, the scopes and the words of the output.
 */

const RESPONSE =
  '`{ done, skipped: [{ target, before, reason }], failed: [{ target, before, reason }], runId, changes: [{ action, target, before, after }] }`. `before` has the `eventId` and the name and the size of the file (and a `warning` when there is one), and `after` the ids of the event and of the attachment. An event that is no longer a calendar draft, or an attachment that changed or is gone, between the plan and the write is in `skipped`; a write that Graph refused is in `failed`. With --dry-run: `{ dryRun: true, changes, skipped }`, and nothing changes. No invitation is sent.';

describe('the docs of the attachment commands of a calendar draft', () => {
  it('put add-calendar-draft-attachment on the calendar-draft class, with its limits and its undo', () => {
    expect(addMeta).toStrictEqual({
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
      responseShape: RESPONSE,
    });
  });

  it('put remove-calendar-draft-attachment on the delete class, with the limit of the run journal', () => {
    expect(removeMeta).toStrictEqual({
      summary:
        'Remove one file attachment of a DRAFT event that create-calendar-draft made. The run journal keeps the bytes of the file (in ~/.ask-marcel/runs, for 30 days), so its undo can attach the file again. An event that is not a calendar draft, an attached item, a link, a picture in the body and a file above 25000000 bytes are refused before any write. Over MCP it runs on run-destructive-command.',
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
      responseShape: RESPONSE,
    });
  });

  it('give the undo of each kind that the two commands record', () => {
    expect(
      Object.keys(undoHandlers)
        .filter((kind) => kind.includes('calendar-draft-attachment') || kind.includes('calendar-draft-file'))
        .toSorted((a, b) => a.localeCompare(b))
    ).toEqual(['delete-calendar-draft-attachment', 'reattach-calendar-draft-file']);
  });
});
