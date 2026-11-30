import { z } from 'zod';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadCommand, ReadCommandMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { formatZodError } from '@ask-marcel/office-core/use-cases/commands/format-zod-error.ts';

/*
 * The file attachments of a To Do task, with no bytes. It is the one source of
 * an attachment id: Graph accepts `$expand=attachments` on a task and returns
 * no `attachments` field (live proof 2026-11-26). Graph says that this list
 * returns no `contentBytes`; the command drops the field if it comes, so a
 * list never puts the bytes of a file in the answer. The command has no OData
 * option: Graph says only that the list takes "some" of them, and no live run
 * proved one.
 */

const schema = z.object({ todoTaskListId: z.string().min(1), todoTaskId: z.string().min(1) });

const BYTES_FIELD = 'contentBytes';

const withoutBytes = (attachment: unknown): unknown =>
  typeof attachment === 'object' && attachment !== null ? Object.fromEntries(Object.entries(attachment).filter(([key]) => key !== BYTES_FIELD)) : attachment;

// A page of attachments under `value[]`, each with no bytes; another answer stays as Graph gave it.
const withoutAttachmentBytes = (body: unknown): unknown => {
  const value = (body as { readonly value?: unknown }).value;
  return Array.isArray(value) ? { ...(body as Record<string, unknown>), value: value.map(withoutBytes) } : body;
};

const execute: ReadCommand['execute'] = async (graph, params) => {
  const parsed = schema.safeParse(params);
  if (!parsed.success) return err({ type: 'validation_error', message: formatZodError(parsed.error) });
  const result = await graph.get(`/me/todo/lists/${parsed.data.todoTaskListId}/tasks/${parsed.data.todoTaskId}/attachments`);
  return result.ok ? ok(withoutAttachmentBytes(result.value)) : result;
};

const meta: ReadCommandMeta = {
  summary:
    'List the file attachments of a Microsoft To Do task, with no bytes. It is the one source of an attachment id, which remove-todo-task-attachment of the write bin takes: `get-todo-task` and `list-todo-tasks` give only `hasAttachments`, and Graph returns no `attachments` field when you expand the attachments of a task.',
  category: 'tasks',
  graphMethod: 'GET',
  graphPathTemplate: '/me/todo/lists/{todo-task-list-id}/tasks/{todo-task-id}/attachments',
  graphDocsUrl: 'https://learn.microsoft.com/en-us/graph/api/todotask-list-attachments',
  options: [
    {
      name: 'todo-task-list-id',
      key: 'todoTaskListId',
      required: true,
      description: 'To Do task list ID. Returned by `{read-bin} list-todo-task-lists`.',
    },
    {
      name: 'todo-task-id',
      key: 'todoTaskId',
      required: true,
      description: 'To Do task ID. Returned by `{read-bin} list-todo-tasks`.',
    },
  ],
  example: "{read-bin} list-todo-task-attachments --todo-task-list-id 'AAMkAGI...' --todo-task-id 'AAMkABC...'",
  responseShape:
    'collection of Microsoft Graph `taskFileAttachment` resources under `value[]`: `id`, `name`, `size`, `contentType`, `lastModifiedDateTime` (and `@odata.type`), with no `contentBytes`: the list never gives the bytes of a file',
  effect: 'read',
  scopesRequired: ['Tasks.Read'],
};

export { execute, meta, schema };
