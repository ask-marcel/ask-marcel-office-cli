import { describe, expect, it } from 'bun:test';
import { createLocalFilesFake } from '@ask-marcel/office-core/test-helpers/local-files-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { TodoStoreFake } from '../../test-helpers/todo-store-fake.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { runWrite, statusesOf, undoWrite } from '../../test-helpers/run-write.ts';

/*
 * The dates of a To Do task when the mailbox is not at UTC (the store is 8
 * hours east of it). Graph gives a date in UTC and, on a write, keeps only the
 * day of the value in the zone of the request. A command that writes a date
 * back (the copy of a move, the undo of an update, of a move and of a delete)
 * must thus send it in the time zone of the mailbox, or the day moves.
 */

const utc = (dateTime: string): { readonly dateTime: string; readonly timeZone: string } => ({ dateTime: `${dateTime}.0000000`, timeZone: 'UTC' });

// The day 2026-11-20, the day 2026-11-18 and 09:30 on 2026-11-19, in the mailbox zone.
const DUE = utc('2026-11-19T16:00:00');
const START = utc('2026-11-17T16:00:00');
const REMINDER = utc('2026-11-19T01:30:00');
const ALL = [DUE, START, REMINDER, true];

// The task of the seed (it has a due day) with a start day and a reminder too.
const storeWithDates = (options: Parameters<typeof createSeededTodoStore>[0] = {}): TodoStoreFake => {
  const todo = createSeededTodoStore(options);
  todo.edit('task-a', { startDateTime: START, reminderDateTime: REMINDER, isReminderOn: true });
  return todo;
};

const datesOf = (todo: TodoStoreFake, taskId: string): ReadonlyArray<unknown> => {
  const task = todo.tasks.get(taskId);
  return [task?.['dueDateTime'], task?.['startDateTime'], task?.['reminderDateTime'], task?.['isReminderOn']];
};

const onlyTaskIn = (todo: TodoStoreFake, listId: string): string => [...todo.tasks.values()].find((task) => task['listId'] === listId)?.id ?? '';

const TASK = { list: 'Tasks', taskId: 'task-a' };

describe('the dates of a To Do task in a mailbox that is not at UTC', () => {
  it('a moved task keeps its due day, its start day and its reminder', async () => {
    const todo = storeWithDates();
    expect(await runWrite(todo.graph, 'move-todo-task', { ...TASK, to: 'Later' })).toMatchObject({ done: 1 });
    expect(datesOf(todo, onlyTaskIn(todo, 'list-b'))).toEqual(ALL);
  });

  it('a task that the undo moves back keeps them', async () => {
    const todo = storeWithDates();
    const journal = createRunJournalFake();
    await runWrite(todo.graph, 'move-todo-task', { ...TASK, to: 'Later' }, { journal });
    expect(statusesOf(await undoWrite(todo.graph, journal, true))).toEqual(['undone']);
    expect(datesOf(todo, onlyTaskIn(todo, 'list-a'))).toEqual(ALL);
  });

  it('a deleted task that the undo makes again keeps them', async () => {
    const todo = storeWithDates();
    const journal = createRunJournalFake();
    await runWrite(todo.graph, 'delete-todo-task', TASK, { journal });
    expect(statusesOf(await undoWrite(todo.graph, journal, true))).toEqual(['undone']);
    expect(datesOf(todo, onlyTaskIn(todo, 'list-a'))).toEqual(ALL);
  });

  it('a task that the ops file moves keeps them', async () => {
    const todo = storeWithDates();
    const files = createLocalFilesFake({ 'ops.json': JSON.stringify({ ops: [{ op: 'move', list: 'Tasks', id: 'task-a', to: 'Later' }] }) });
    expect(await runWrite(todo.graph, 'apply-todo-ops', { file: 'ops.json' }, { files })).toMatchObject({ done: 1 });
    expect(datesOf(todo, onlyTaskIn(todo, 'list-b'))).toEqual(ALL);
  });

  it('the undo of a removed due day and start day gives the same days back', async () => {
    const todo = storeWithDates();
    const journal = createRunJournalFake();
    await runWrite(todo.graph, 'update-todo-task', { ...TASK, due: 'none', start: 'none' }, { journal });
    expect(datesOf(todo, 'task-a')).toEqual([null, null, REMINDER, true]);
    expect(statusesOf(await undoWrite(todo.graph, journal, true))).toEqual(['undone']);
    expect(datesOf(todo, 'task-a')).toEqual(ALL);
  });

  it('the undo of a changed due day gives the day of before back', async () => {
    const todo = storeWithDates();
    const journal = createRunJournalFake();
    await runWrite(todo.graph, 'update-todo-task', { ...TASK, due: '2026-12-01' }, { journal });
    expect(todo.tasks.get('task-a')?.['dueDateTime']).toEqual(utc('2026-11-30T16:00:00'));
    expect(statusesOf(await undoWrite(todo.graph, journal, true))).toEqual(['undone']);
    expect(datesOf(todo, 'task-a')).toEqual(ALL);
  });

  it('none turns the reminder off and removes its time, and the undo gives both back', async () => {
    const todo = storeWithDates();
    const journal = createRunJournalFake();
    await runWrite(todo.graph, 'update-todo-task', { ...TASK, reminder: 'none' }, { journal });
    expect(datesOf(todo, 'task-a')).toEqual([DUE, START, null, false]);
    expect(statusesOf(await undoWrite(todo.graph, journal, true))).toEqual(['undone']);
    expect(datesOf(todo, 'task-a')).toEqual(ALL);
  });

  it('a completed task that moves keeps its day of completion, which Graph keeps at 00:00 UTC', async () => {
    const todo = storeWithDates();
    const completed = utc('2026-11-18T00:00:00');
    todo.edit('task-a', { status: 'completed', completedDateTime: completed });
    await runWrite(todo.graph, 'move-todo-task', { ...TASK, to: 'Later' });
    expect(todo.tasks.get(onlyTaskIn(todo, 'list-b'))).toMatchObject({ status: 'completed', completedDateTime: completed, dueDateTime: DUE });
  });

  it('reads the time zone of the mailbox only for a task that has a date', async () => {
    const todo = createSeededTodoStore();
    todo.edit('task-a', { dueDateTime: null });
    expect(await runWrite(todo.graph, 'move-todo-task', { ...TASK, to: 'Later' })).toMatchObject({ done: 1 });
    expect(todo.calls.filter((call) => call.includes('mailboxSettings'))).toEqual([]);
  });
});

describe('a Graph that does not give the dates in the time zone of the mailbox', () => {
  const refusal = { error: { code: 'todo_dates_not_in_zone' } };

  it('refuses the move and makes no copy', async () => {
    const todo = storeWithDates({ ignoresTimeZoneHeader: true });
    expect(await runWrite(todo.graph, 'move-todo-task', { ...TASK, to: 'Later' })).toMatchObject(refusal);
    expect(onlyTaskIn(todo, 'list-b')).toBe('');
    expect(datesOf(todo, 'task-a')).toEqual(ALL);
  });

  it('refuses the delete and keeps the task', async () => {
    const todo = storeWithDates({ ignoresTimeZoneHeader: true });
    expect(await runWrite(todo.graph, 'delete-todo-task', TASK)).toMatchObject(refusal);
    expect(datesOf(todo, 'task-a')).toEqual(ALL);
  });

  it('refuses a change of a date and changes nothing', async () => {
    const todo = storeWithDates({ ignoresTimeZoneHeader: true });
    expect(await runWrite(todo.graph, 'update-todo-task', { ...TASK, due: 'none' })).toMatchObject(refusal);
    expect(datesOf(todo, 'task-a')).toEqual(ALL);
  });

  it('still changes a field that is not a date', async () => {
    const todo = storeWithDates({ ignoresTimeZoneHeader: true });
    expect(await runWrite(todo.graph, 'update-todo-task', { ...TASK, title: 'Send it' })).toMatchObject({ done: 1 });
    expect(todo.tasks.get('task-a')).toMatchObject({ title: 'Send it', dueDateTime: DUE });
  });
});
