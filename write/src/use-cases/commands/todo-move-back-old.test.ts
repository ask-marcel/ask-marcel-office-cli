import { describe, expect, it } from 'bun:test';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { RUN_ID, runWrite } from '../../test-helpers/run-write.ts';
import type { TodoStoreFake } from '../../test-helpers/todo-store-fake.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * The journal of a move and the CLI versions: a run of version 3.2.0 has a
 * record of version 1, and an undo of 3.2.0 that was killed left no word in it.
 */

type Moved = { readonly todo: TodoStoreFake; readonly journal: RunJournalFake };
type OldRecord = { version: number; changes: Array<{ undo: { keepsProgress?: boolean } }> };

const recordOf = (journal: RunJournalFake): OldRecord => journal.records.get(RUN_ID) as OldRecord;

// A move, with its record as version 3.2.0 writes it.
const movedByOld = async (): Promise<Moved> => {
  const todo = createSeededTodoStore();
  const journal = createRunJournalFake();
  await runWrite(todo.graph, 'move-todo-task', { list: 'Tasks', taskId: 'task-a', to: 'Later' }, { journal });
  const record = recordOf(journal);
  record.version = 1;
  for (const change of record.changes) delete change.undo.keepsProgress;
  return { todo, journal };
};

const undo = async ({ todo, journal }: Moved): Promise<UndoReport['changes'][number] | undefined> => {
  const report = await undoRun({ journal, graph: todo.graph, handlers: undoHandlers, now: () => new Date('2026-11-18T09:10:00.000Z') }, RUN_ID, true);
  return report.ok ? report.value.changes[0] : undefined;
};

const idsIn = (todo: TodoStoreFake, listId: string): ReadonlyArray<string> => [...todo.tasks.values()].filter((task) => task['listId'] === listId).map((task) => task.id);

describe('the journal of a move, between version 3.2.0 and this version', () => {
  it('has version 2, which 3.2.0 refuses', async () => {
    const todo = createSeededTodoStore();
    const journal = createRunJournalFake();
    await runWrite(todo.graph, 'move-todo-task', { list: 'Tasks', taskId: 'task-a', to: 'Later' }, { journal });
    expect(recordOf(journal)).toMatchObject({ version: 2, changes: [{ undo: { kind: 'move-todo-task-back', keepsProgress: true } }] });
  });

  it('of 3.2.0 is undone as before, and has version 2 after it', async () => {
    const run = await movedByOld();
    expect((await undo(run))?.status).toBe('undone');
    expect([idsIn(run.todo, 'list-a').length, idsIn(run.todo, 'list-b').length]).toEqual([1, 0]);
    expect(recordOf(run.journal).version).toBe(2);
  });

  it('of 3.2.0, with a copy that its killed undo can have left, changes nothing and names both tasks', async () => {
    const run = await movedByOld();
    await run.todo.graph.post('/me/todo/lists/list-a/tasks', { title: 'Send the report' });
    const [copy, original] = [idsIn(run.todo, 'list-a')[0], idsIn(run.todo, 'list-b')[0]];
    const calls = run.todo.calls.length;
    expect(await undo(run)).toMatchObject({
      status: 'failed',
      reason: `A task with the same title came into the list after the move (task ${copy} in list list-a). It can be the copy of an earlier undo that was stopped, so this undo changes nothing. The moved task is task ${original} in list list-b. Look at the two tasks in To Do. If the copy is not complete, delete it and run this undo again. If it is complete, delete the moved task: then nothing is left to undo. If it is another task, move the task by hand.`,
    });
    expect(run.todo.calls.slice(calls).every((call) => call.startsWith('GET '))).toBe(true);
    expect(recordOf(run.journal).version).toBe(1);
  });
});
