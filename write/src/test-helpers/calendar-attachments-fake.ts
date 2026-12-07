import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { CalendarStoreFake, Event } from './calendar-store-fake.ts';
import { createCalendarStoreFake } from './calendar-store-fake.ts';
import type { StoredAttachment } from './draft-attachments-fake.ts';
import { listedSize } from './draft-attachments-fake.ts';

/**
 * A calendar with files on its events, for the tests of the attachment
 * commands of a calendar draft. It puts the attachments of each event on the
 * calendar of calendar-store-fake.ts. As Graph does: a GET of an event gives
 * `hasAttachments`; the list of the attachments gives a size 170 bytes larger
 * than the file; a GET of one attachment with no `$select` gives its
 * `contentBytes`; a change of the files gives the event a new
 * `lastModifiedDateTime`; the delete of an event deletes its files.
 *
 * Each request of the files goes in `calls` of the calendar as `<METHOD>
 * <path without query>` (an upload as `UPLOAD <attachments path>`), and in
 * `paths` with its query. `failures` and `answers` of the calendar change
 * these requests too. `onCall` runs before each request of the files, so a
 * test can change the calendar between the plan and the write.
 */
export type CalendarAttachmentsFake = CalendarStoreFake & {
  readonly files: Map<string, StoredAttachment[]>;
  onCall: (call: string) => void;
  /** Upload answers with no attachment id, as an upload session that ends with no Location. */
  uploadWithoutId: boolean;
};

const notFound: GraphError = { type: 'api_error', status: 404, code: 'ErrorItemNotFound', message: 'The specified object was not found in the store.' };

const metaOf = (attachment: StoredAttachment): Record<string, unknown> => ({
  '@odata.type': attachment.type ?? '#microsoft.graph.fileAttachment',
  id: attachment.id,
  name: attachment.name,
  size: listedSize(attachment),
  contentType: attachment.contentType ?? 'application/octet-stream',
  isInline: attachment.isInline ?? false,
});

// The event id and the attachment id of a path `/me/events/{id}/attachments/{id}`; no event id for another path.
const partsOf = (raw: string): { readonly eventId?: string; readonly attachmentId?: string } => {
  const [, me, events, eventId, part, attachmentId] = (raw.split('?')[0] ?? '').split('/');
  return me === 'me' && events === 'events' && part === 'attachments' ? { eventId, attachmentId } : {};
};

export const createCalendarAttachmentsFake = (seed: ReadonlyArray<Event> = [], files: Record<string, ReadonlyArray<StoredAttachment>> = {}): CalendarAttachmentsFake => {
  const calendar = createCalendarStoreFake(seed);
  const stored = new Map(Object.entries(files).map(([id, items]) => [id, structuredClone([...items])]));
  let made = 0;
  const fake: CalendarAttachmentsFake = { ...calendar, graph: { ...calendar.graph }, files: stored, onCall: () => undefined, uploadWithoutId: false };

  // Logs the request; its failure or its given answer, or undefined.
  const log = (method: string, raw: string): Result<unknown, GraphError> | undefined => {
    const call = `${method} ${raw.split('?')[0] ?? ''}`;
    fake.onCall(call);
    calendar.calls.push(call);
    const failure = calendar.failures.get(call);
    if (failure !== undefined) return err(failure);
    return calendar.answers.has(call) ? ok(calendar.answers.get(call)) : undefined;
  };

  const readFile = (raw: string, eventId: string, attachmentId: string | undefined): Result<unknown, GraphError> => {
    const items = stored.get(eventId) ?? [];
    if (!calendar.events.has(eventId)) return err(notFound);
    if (attachmentId === undefined) return ok({ value: items.map(metaOf) });
    const attachment = items.find((item) => item.id === attachmentId);
    if (attachment === undefined) return err(notFound);
    return ok(raw.includes('?') ? metaOf(attachment) : { ...metaOf(attachment), contentBytes: attachment.contentBytes });
  };

  const removeFile = (eventId: string, attachmentId: string | undefined): Result<unknown, GraphError> => {
    const items = stored.get(eventId) ?? [];
    const at = items.findIndex((item) => item.id === attachmentId);
    if (at < 0) return err(notFound);
    items.splice(at, 1);
    calendar.edit(eventId, {});
    return ok(undefined);
  };

  const withFiles = (raw: string, read: Result<unknown, GraphError>): Result<unknown, GraphError> => {
    const eventId = (raw.split('?')[0] ?? '').split('/')[3] ?? '';
    if (!read.ok || typeof read.value !== 'object' || read.value === null || !calendar.events.has(eventId)) return read;
    return ok({ ...read.value, hasAttachments: (stored.get(eventId) ?? []).length > 0 });
  };

  fake.graph.get = async (raw, headers) => {
    const { eventId, attachmentId } = partsOf(raw);
    if (eventId === undefined) return withFiles(raw, await calendar.graph.get(raw, headers));
    calendar.paths.push(raw);
    return log('GET', raw) ?? readFile(raw, eventId, attachmentId);
  };

  fake.graph.delete = async (raw) => {
    const { eventId, attachmentId } = partsOf(raw);
    if (eventId !== undefined) return log('DELETE', raw) ?? removeFile(eventId, attachmentId);
    const deleted = await calendar.graph.delete(raw);
    if (deleted.ok) stored.delete(raw.split('/')[3] ?? '');
    return deleted;
  };

  fake.graph.uploadAttachment = async (target, file) => {
    const eventId = target.kind === 'calendar-draft' ? target.eventId : '';
    const given = log('UPLOAD', `/me/events/${eventId}/attachments`);
    if (given !== undefined && !given.ok) return given;
    if (!calendar.events.has(eventId)) return err(notFound);
    made += 1;
    const id = `ev-att-${made}`;
    const bytes = Buffer.from(file.bytes).toString('base64');
    stored.set(eventId, [
      ...(stored.get(eventId) ?? []),
      { id, name: file.name, contentBytes: bytes, ...(file.contentType === undefined ? {} : { contentType: file.contentType }) },
    ]);
    calendar.edit(eventId, {});
    return ok({ ...(fake.uploadWithoutId ? {} : { id }), name: file.name, size: file.bytes.byteLength });
  };

  return fake;
};
