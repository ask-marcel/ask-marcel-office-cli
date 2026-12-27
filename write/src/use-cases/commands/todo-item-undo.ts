import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { UndoCheck, UndoHandlers } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { GraphReads } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { attachAgain, savedFileSchema } from './saved-file.ts';
import { attachmentsPath, readAttachments } from './todo-item-ops.ts';
import { readListName } from './todo-list-ops.ts';
import { readTask, taskPath } from './todo-reader.ts';
import { readStep, stepsPath, stepStateSchema } from './todo-step-ops.ts';
import { canonical, checkRead, checkTask, createTodoUndoHandler, notThere } from './todo-undo-handler.ts';
import type { LostThing, Made } from './undo-make-again.ts';
import { madeOf, makeAgain, RENAME, TAKE_AWAY } from './undo-make-again.ts';

/*
 * The undo of the changes of the items of a task (steps, linked resources,
 * attachments) and of a list. An item that the undo adds again gets a new id;
 * a step added again also loses the date it was checked. No command deletes a
 * list, so the undo of a new list refuses and keeps the list.
 */

const ids = { listId: graphIdSchema, taskId: graphIdSchema };
const stepSchema = z.object({ ...ids, stepId: graphIdSchema, set: stepStateSchema });
const restoreStepSchema = stepSchema.extend({ before: stepStateSchema });
const recreateStepSchema = z.object({ ...ids, step: stepStateSchema });
const linkSchema = z.object({ ...ids, linkedResourceId: graphIdSchema, set: z.record(z.string(), z.string()) });
// Graph lists an attachment with a size that is not the size of the file, so the check compares the name only: an attachment cannot change.
const fileSchema = z.object({ ...ids, attachmentId: graphIdSchema, name: z.string() });
const reattachSchema = z.object({ ...ids, file: savedFileSchema });
const listSchema = z.object({ listId: graphIdSchema });
const listNameSchema = listSchema.extend({ before: z.string(), set: z.string() });

type Place = { readonly listId: GraphId; readonly taskId: GraphId };

const linkFieldsSchema = z.record(z.string(), z.unknown());

// The step is as the run left it: the text and the check mark that the run set.
const checkStep = async (reads: GraphReads, data: z.infer<typeof stepSchema>): Promise<Result<UndoCheck, GraphError>> => {
  const task = await readTask(reads, data.listId, data.taskId);
  if (!task.ok) return notThere(task.error);
  return checkRead(await readStep(reads, task.value, data.stepId), (step) => canonical({ displayName: step.displayName, isChecked: step.isChecked }) === canonical(data.set));
};

const placeOf = (data: Place): string => `task ${data.taskId} in list ${data.listId}`;

const lostStep = (graph: WriteGraph, data: z.infer<typeof recreateStepSchema>): LostThing => {
  const path = stepsPath(data.listId, data.taskId);
  return {
    noun: 'step',
    place: placeOf(data),
    ifOther: RENAME,
    pathOf: (id) => `${path}/${id}`,
    listed: { path, items: 'steps', of: 'a To Do task', same: (step) => step['displayName'] === data.step.displayName },
    make: async () => {
      const added = await graph.post(path, data.step);
      return added.ok ? ok(madeOf(linkFieldsSchema.safeParse(added.value).data?.['id'])) : added;
    },
  };
};

const lostFile = (graph: WriteGraph, data: z.infer<typeof reattachSchema>): LostThing => {
  const path = attachmentsPath(data.listId, data.taskId);
  return {
    noun: 'file',
    place: placeOf(data),
    ifOther: TAKE_AWAY,
    pathOf: (id) => `${path}/${id}`,
    listed: { path, items: 'attachments', of: 'a To Do task', same: (file) => file['name'] === data.file.name },
    make: async () => attachAgain(graph, { kind: 'todo-task', listId: data.listId, taskId: data.taskId }, data.file),
  };
};

const nowOf = (made: Result<Made, GraphError>, { listId, taskId }: Place, key: 'stepId' | 'attachmentId'): Result<unknown, GraphError> => {
  if (!made.ok) return made;
  return ok(made.value.id === undefined ? {} : { now: { listId, taskId, [key]: made.value.id } });
};

/** The refusal of the undo of a new list. */
export const LIST_KEPT = 'No command of this CLI deletes a To Do list, so this undo keeps the list that the run created. Delete it in To Do if you do not want it.';

/** The handler of each kind of undo of an item of a task or of a list. */
export const ITEM_UNDO_HANDLERS: UndoHandlers = {
  'delete-created-todo-step': createTodoUndoHandler(
    stepSchema,
    async (reads, data) => checkStep(reads, data),
    async (graph, data) => graph.delete(`${stepsPath(data.listId, data.taskId)}/${data.stepId}`)
  ),
  'restore-todo-step': createTodoUndoHandler(
    restoreStepSchema,
    async (reads, data) => checkStep(reads, data),
    async (graph, data) => graph.patch(`${stepsPath(data.listId, data.taskId)}/${data.stepId}`, data.before)
  ),
  'recreate-todo-step': createTodoUndoHandler(
    recreateStepSchema,
    async (reads, data) => checkTask(reads, data.listId, data.taskId, () => true),
    async (graph, data, progress) => nowOf(await makeAgain(graph, lostStep(graph, data), progress), data, 'stepId')
  ),
  'delete-created-todo-link': createTodoUndoHandler(
    linkSchema,
    async (reads, data) =>
      checkRead(await reads.get(`${taskPath(data.listId, data.taskId)}/linkedResources/${data.linkedResourceId}`), (link) => {
        const now = linkFieldsSchema.safeParse(link).data ?? {};
        return Object.keys(data.set).every((key) => now[key] === data.set[key]);
      }),
    async (graph, data) => graph.delete(`${taskPath(data.listId, data.taskId)}/linkedResources/${data.linkedResourceId}`)
  ),
  'delete-created-todo-attachment': createTodoUndoHandler(
    fileSchema,
    async (reads, data) => {
      const task = await readTask(reads, data.listId, data.taskId);
      if (!task.ok) return notThere(task.error);
      const all = await readAttachments(reads, task.value);
      if (!all.ok) return all;
      const now = all.value.find((item) => item.id === data.attachmentId);
      if (now === undefined) return ok('missing');
      return ok(now.name === data.name ? 'ready' : 'changed');
    },
    async (graph, data) => graph.delete(`${attachmentsPath(data.listId, data.taskId)}/${data.attachmentId}`)
  ),
  'reattach-todo-file': createTodoUndoHandler(
    reattachSchema,
    async (reads, data) => checkTask(reads, data.listId, data.taskId, () => true),
    async (graph, data, progress) => nowOf(await makeAgain(graph, lostFile(graph, data), progress), data, 'attachmentId')
  ),
  'todo-list-created': createTodoUndoHandler(
    listSchema,
    async () => err({ type: 'validation_error', code: 'no_list_delete', message: LIST_KEPT }),
    async () => err({ type: 'validation_error', code: 'no_list_delete', message: LIST_KEPT })
  ),
  'restore-todo-list-name': createTodoUndoHandler(
    listNameSchema,
    async (reads, data) => checkRead(await readListName(reads, data.listId), (name) => name === data.set),
    async (graph, data) => graph.patch(`/me/todo/lists/${data.listId}`, { displayName: data.before })
  ),
};
