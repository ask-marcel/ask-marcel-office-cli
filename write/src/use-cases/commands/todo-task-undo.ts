import { z } from 'zod';
import type { UndoHandlers } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { graphIdSchema } from '../../domain/graph-id.ts';
import { moveTaskBack } from './todo-move-back.ts';
import { recreateSchema, recreateTask } from './todo-recreate.ts';
import { taskPath } from './todo-reader.ts';
import { canonical, checkTask, createTodoUndoHandler, listThere } from './todo-undo-handler.ts';

/*
 * The undo of the changes of a task. Each check reads the task: an undo that
 * deletes or moves a task runs only if the task has the `lastModifiedDateTime`
 * that the run left; the undo of an update compares the fields that the run
 * set, so a later change of another field or of a step does not stop it. A
 * task that the undo creates again, or moves back, gets a new id.
 */

const ids = { listId: graphIdSchema, taskId: graphIdSchema };
const stampedSchema = z.object({ ...ids, stamp: z.string() });
const fieldsSchema = z.object({ ...ids, before: z.record(z.string(), z.unknown()), set: z.record(z.string(), z.unknown()) });
const backSchema = stampedSchema.extend({ backTo: graphIdSchema });

/** The handler of each kind of undo of a task change. */
export const TASK_UNDO_HANDLERS: UndoHandlers = {
  'delete-created-todo-task': createTodoUndoHandler(
    stampedSchema,
    async (reads, data) => checkTask(reads, data.listId, data.taskId, (task) => task.stamp === data.stamp),
    async (graph, data) => graph.delete(taskPath(data.listId, data.taskId))
  ),
  'restore-todo-task-fields': createTodoUndoHandler(
    fieldsSchema,
    async (reads, data) =>
      checkTask(reads, data.listId, data.taskId, (task) => Object.keys(data.set).every((key) => canonical(task.fields[key] ?? null) === canonical(data.set[key]))),
    async (graph, data) => graph.patch(taskPath(data.listId, data.taskId), data.before)
  ),
  'recreate-todo-task': createTodoUndoHandler(recreateSchema, async (reads, data) => listThere(reads, data.listId), recreateTask),
  'move-todo-task-back': createTodoUndoHandler(
    backSchema,
    async (reads, data) => {
      const target = await listThere(reads, data.backTo);
      if (!target.ok || target.value !== 'ready') return target;
      return checkTask(reads, data.listId, data.taskId, (task) => task.stamp === data.stamp);
    },
    moveTaskBack
  ),
};
