import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { createCalendarAttachmentsFake } from './calendar-attachments-fake.ts';
import { createCalendarStoreFake, seededDraft } from './calendar-store-fake.ts';
import { createDraftAttachmentsFake, DRAFTS_ID, textAttachment } from './draft-attachments-fake.ts';
import { createPlannerStoreFake } from './planner-store-fake.ts';
import { runWrite } from './run-write.ts';
import { withItems } from './todo-scenarios.ts';
import { createSeededTodoStore } from './todo-store-fake.ts';

/**
 * One world for each thing that an undo makes again: a run deleted the thing,
 * and its journal is there. `there` gives the ids of the things with its name,
 * `drop` deletes one as a person would. The list of the things (`LIST`) gives
 * those of the store as made after the run, and those of `more`.
 */
export type Listed = { readonly id: string; readonly createdDateTime?: string; readonly lastModifiedDateTime?: string; readonly [name: string]: string | undefined };

export type World = {
  readonly graph: WriteGraph;
  readonly journal: RunJournalFake;
  readonly there: () => ReadonlyArray<string>;
  readonly drop: (id: string) => void;
  /** Older or newer things of the same name, only in the list. */
  readonly more: Listed[];
  /** The full path of the list. */
  readonly list: string;
};

type Item = Record<string, unknown>;
type Stored = { readonly graph: WriteGraph; readonly items: () => ReadonlyArray<Item>; readonly drop: (id: string) => void };

// After the clock of the run, as a copy of an undo is.
const MADE_AT = '2026-11-18T10:30:00Z';

const worldOf = async (stored: Stored, list: string, name: Item, command: string, params: Record<string, string>): Promise<World> => {
  const journal = createRunJournalFake();
  const more: Listed[] = [];
  const isSame = (item: Item): boolean => Object.entries(name).every(([key, value]) => item[key] === value);
  const run = await runWrite(stored.graph, command, params, { journal });
  if (run['done'] !== 1) throw new Error(`${command} did not run: ${JSON.stringify(run)}`);
  const listed = (): Result<unknown, never> =>
    ok({ value: [...more.map((item) => ({ ...name, ...item })), ...stored.items().map((item) => ({ ...item, createdDateTime: MADE_AT, lastModifiedDateTime: MADE_AT }))] });
  return {
    graph: { ...stored.graph, get: async (path, headers) => (path === list ? listed() : stored.graph.get(path, headers)) },
    journal,
    there: () =>
      stored
        .items()
        .filter(isSame)
        .map((item) => String(item['id'])),
    drop: stored.drop,
    more,
    list,
  };
};

const EVENTS =
  "/me/events?$filter=singleValueExtendedProperties/Any(ep:%20ep/id%20eq%20'String%20%7B6b1f3c2e-9d47-4e8a-a5c1-3f20d7b9e461%7D%20Name%20askMarcelCalendarDraft'%20and%20ep/value%20eq%20'create-calendar-draft')&$select=id,subject,createdDateTime&$top=100";

const TASK = '/me/todo/lists/list-a/tasks/task-a';

const todoItem = async (kind: 'steps' | 'files', list: string, name: Item, command: string, params: Record<string, string>): Promise<World> => {
  const todo = createSeededTodoStore();
  await withItems(todo);
  const stored: Stored = { graph: todo.graph, items: () => [...todo[kind].values()], drop: (id) => todo[kind].delete(id) };
  return worldOf(stored, list, name, command, { list: 'Tasks', taskId: 'task-a', ...params });
};

const NOTES = textAttachment('a1', 'notes.txt', 'Meeting notes.', { contentType: 'text/plain' });

const mailFile = async (): Promise<World> => {
  const mail = createDraftAttachmentsFake([{ id: 'd1', isDraft: true, parentFolderId: DRAFTS_ID, attachments: [NOTES] }]);
  const files = mail.messages.get('d1')?.attachments ?? [];
  const drop = (id: string): unknown =>
    files.splice(
      files.findIndex((file) => file.id === id),
      1
    );
  const params = { messageId: 'd1', attachmentId: 'a1' };
  return worldOf(
    { graph: mail.graph, items: () => files, drop },
    '/me/messages/d1/attachments?$select=id,name,lastModifiedDateTime',
    { name: 'notes.txt' },
    'remove-mail-draft-attachment',
    params
  );
};

const calendarFile = async (): Promise<World> => {
  const calendar = createCalendarAttachmentsFake([seededDraft('ev-a')], { 'ev-a': [NOTES] });
  const items = (): ReadonlyArray<Item> => calendar.files.get('ev-a') ?? [];
  const drop = (id: string): unknown =>
    calendar.files.set(
      'ev-a',
      (calendar.files.get('ev-a') ?? []).filter((file) => file.id !== id)
    );
  const params = { eventId: 'ev-a', attachmentId: 'a1' };
  const list = '/me/events/ev-a/attachments?$select=id,name,lastModifiedDateTime';
  return worldOf({ graph: calendar.graph, items, drop }, list, { name: 'notes.txt' }, 'remove-calendar-draft-attachment', params);
};

const calendarDraft = async (): Promise<World> => {
  const calendar = createCalendarStoreFake([seededDraft('ev-a')]);
  const stored: Stored = { graph: calendar.graph, items: () => [...calendar.events.values()], drop: (id) => calendar.events.delete(id) };
  return worldOf(stored, EVENTS, { subject: '[DRAFT] Budget review' }, 'delete-calendar-draft', { eventId: 'ev-a' });
};

const plannerItem = async (kind: 'tasks' | 'buckets', name: Item, command: string, params: Record<string, string>): Promise<World> => {
  const planner = createPlannerStoreFake();
  const items = (): ReadonlyArray<Item> => [...planner.items].filter(([path]) => path.startsWith(`/planner/${kind}/`) && path.split('/').length === 4).map(([, item]) => item);
  const drop = (id: string): void => {
    planner.items.delete(`/planner/${kind}/${id}`);
    planner.items.delete(`/planner/${kind}/${id}/details`);
  };
  // Planner gives a bucket no date.
  const world = await worldOf({ graph: planner.graph, items, drop }, `/planner/plans/plan-1/${kind}`, name, command, params);
  return kind === 'tasks' ? world : { ...world, graph: planner.graph };
};

/** The worlds by the noun and the place in the message of the undo. */
export const WORLDS: Readonly<Record<string, () => Promise<World>>> = {
  'step in task task-a in list list-a': async () => todoItem('steps', `${TASK}/checklistItems`, { displayName: 'Read the draft' }, 'delete-todo-task-step', { stepId: 'step-a' }),
  'file in task task-a in list list-a': async () => todoItem('files', `${TASK}/attachments`, { name: 'b.bin' }, 'remove-todo-task-attachment', { attachmentId: 'file-x' }),
  'file in a mail draft (d1)': mailFile,
  'file in a calendar draft (ev-a)': calendarFile,
  'calendar draft in your calendar': calendarDraft,
  'bucket in plan plan-1': async () => plannerItem('buckets', { name: 'Doing' }, 'delete-planner-bucket', { bucketId: 'bucket-b' }),
  'task in plan plan-1': async () => plannerItem('tasks', { title: 'Write the report' }, 'delete-planner-task', { taskId: 'task-1' }),
};
