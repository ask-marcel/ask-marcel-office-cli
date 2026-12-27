import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { RUN_ID, runWrite } from '../../test-helpers/run-write.ts';
import { tasksIn, withItems } from '../../test-helpers/todo-scenarios.ts';
import type { TodoStoreFake } from '../../test-helpers/todo-store-fake.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * The undo of a deleted task after an earlier undo that did not come to its
 * end: killed at any of its requests or saves, or still at work. No undo makes
 * the task a second time.
 */

const START = Date.parse('2026-11-18T09:10:00.000Z');
const KILLED = 'killed';

type Listed = Record<string, unknown>;
type Deleted = { readonly todo: TodoStoreFake; readonly journal: RunJournalFake };

const listing = (todo: TodoStoreFake, more: ReadonlyArray<Listed> = []): WriteGraph => ({
  ...todo.graph,
  get: async (path, headers) =>
    path === '/me/todo/lists/list-a/tasks?$top=100'
      ? ok({ value: [...more, ...tasksIn(todo, 'list-a').map((task) => ({ ...task, createdDateTime: '2026-11-18T10:30:00Z' }))] })
      : todo.graph.get(path, headers),
});

const deleted = async (): Promise<Deleted> => {
  const todo = createSeededTodoStore();
  await withItems(todo);
  const journal = createRunJournalFake();
  await runWrite(todo.graph, 'delete-todo-task', { list: 'Tasks', taskId: 'task-a' }, { journal });
  return { todo, journal };
};

const undo = async (graph: WriteGraph, journal: RunJournalFake, minutes: number): Promise<UndoReport['changes'][number]> => {
  const report = await undoRun({ journal, graph, handlers: undoHandlers, now: () => new Date(START + minutes * 60_000) }, RUN_ID, true);
  const change = report.ok ? report.value.changes[0] : undefined;
  if (change === undefined) throw new Error('closed');
  return change;
};

// The requests and the saves of an undo that is killed at the step number `at` (from 0), before or after it is done.
const killedAt = (
  { todo, journal }: Deleted,
  at: number,
  when: 'before' | 'after'
): { readonly graph: WriteGraph; readonly journal: RunJournalFake; readonly count: () => number } => {
  let count = 0;
  const step = async <T>(act: () => Promise<T>): Promise<T> => {
    const hit = count++ === at;
    if (hit && when === 'before') throw new Error(KILLED);
    const answer = await act();
    if (hit) throw new Error(KILLED);
    return answer;
  };
  const graph = listing(todo);
  return {
    graph: {
      ...graph,
      get: async (path, headers) => step(async () => graph.get(path, headers)),
      post: async (path, body) => step(async () => graph.post(path, body)),
      uploadAttachment: async (target, file) => step(async () => graph.uploadAttachment(target, file)),
    },
    journal: { ...journal, save: async (runId, record) => step(async () => journal.save(runId, record)) },
    count: () => count,
  };
};

const found = (copy: string): string =>
  `An earlier undo of this delete did not finish, and the task can be there again already (task ${copy} in list list-a). This undo makes no second one. Look at that task in To Do. If it is complete, nothing is left to undo. If it is not complete, delete it and run this undo again. If it is another task, make the deleted task again by hand.`;

describe('the undo of a deleted task after an undo that was killed', () => {
  it('never makes the task a second time, whatever request or save the first undo was killed at', async () => {
    const whole = killedAt(await deleted(), -1, 'before');
    expect((await undo(whole.graph, whole.journal, 0)).status).toBe('undone');
    expect(whole.count()).toBeGreaterThan(10);
    const outcomes = new Set<string>();
    for (let at = 0; at < whole.count(); at += 1) {
      for (const when of ['before', 'after'] as const) {
        const world = await deleted();
        const first = killedAt(world, at, when);
        expect(await undo(first.graph, first.journal, 0).catch((error: Error) => error.message)).toBe(KILLED);
        for (const minutes of [1, 30, 31]) {
          const next = await undo(listing(world.todo), world.journal, minutes).catch(() => ({ status: 'closed' }));
          outcomes.add(next.status);
          const there = tasksIn(world.todo, 'list-a').length;
          expect([at, when, there <= 1, next.status !== 'undone' || there === 1]).toEqual([at, when, true, true]);
        }
        expect([at, when, tasksIn(world.todo, 'list-a').length]).toEqual([at, when, 1]);
      }
    }
    expect(outcomes).toEqual(new Set(['closed', 'failed', 'undone']));
  });

  it('only names the task when the first undo made all of it', async () => {
    const { todo, journal } = await deleted();
    const lastSave: RunJournalFake = {
      ...journal,
      save: async (runId, record) => (JSON.stringify(record).includes('undoneAt') ? Promise.reject(new Error(KILLED)) : journal.save(runId, record)),
    };
    await undo(todo.graph, lastSave, 0).catch(() => undefined);
    const [copy] = tasksIn(todo, 'list-a');
    const calls = todo.calls.length;
    expect(await undo(todo.graph, journal, 0)).toMatchObject({ status: 'undone', now: { listId: 'list-a', taskId: copy?.['id'] } });
    expect(todo.calls.slice(calls).every((call) => call.startsWith('GET '))).toBe(true);
  });

  it('names a task that is not complete, and makes it again when that one is deleted', async () => {
    const { todo, journal } = await deleted();
    await undo({ ...todo.graph, uploadAttachment: async () => Promise.reject(new Error(KILLED)) }, journal, 0).catch(() => undefined);
    const copy = String(tasksIn(todo, 'list-a')[0]?.['id']);
    expect(await undo(todo.graph, journal, 60)).toMatchObject({ status: 'failed', reason: found(copy) });
    todo.tasks.delete(copy);
    expect((await undo(todo.graph, journal, 61)).status).toBe('undone');
    expect(tasksIn(todo, 'list-a')).toHaveLength(1);
  });
});

describe('the undo of a deleted task when it is not known if the task was made', () => {
  const killedAtCreate = async (): Promise<Deleted> => {
    const world = await deleted();
    await undo({ ...world.todo.graph, post: async () => Promise.reject(new Error(KILLED)) }, world.journal, 0).catch(() => undefined);
    return world;
  };

  it('waits while the first undo can still be at work', async () => {
    const { todo, journal } = await killedAtCreate();
    expect((await undo(listing(todo), journal, 5)).reason).toBe(
      'An earlier undo of this delete started less than 10 minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait 10 minutes, then run this undo again.'
    );
    expect(tasksIn(todo, 'list-a')).toEqual([]);
  });

  it('passes over a task of the same title that is older than the last change of the deleted task', async () => {
    const { todo, journal } = await killedAtCreate();
    const older = { id: 'old', title: 'Send the report', createdDateTime: '2026-11-01T08:00:00Z' };
    expect((await undo(listing(todo, [older]), journal, 10)).status).toBe('undone');
  });

  // A deleted task in a run of version 3.2.0, with a task of the same title made at `createdDateTime`.
  const undoOld = async (createdDateTime: string, startedAt?: string): Promise<UndoReport['changes'][number]> => {
    const { todo, journal } = await deleted();
    const record = journal.records.get(RUN_ID) as { version: number; startedAt: string; changes: Array<{ undo: { data: Record<string, unknown>; keepsProgress?: boolean } }> };
    record.version = 1;
    record.startedAt = startedAt ?? record.startedAt;
    for (const { undo: step } of record.changes) {
      delete step.keepsProgress;
      delete step.data['stamp'];
    }
    return undo(listing(todo, [{ id: 'other', title: 'Send the report', createdDateTime }]), journal, 0);
  };

  it('of version 3.2.0, passes over a task of the same title that is more than one day older than the run', async () => {
    expect((await undoOld('2026-10-01T08:00:00Z')).status).toBe('undone');
    expect((await undoOld('2026-11-17T09:05:06.999Z')).status).toBe('undone');
    expect((await undoOld('2026-11-17T09:05:07.000Z')).reason).toContain('(task other in list list-a)');
    expect((await undoOld('2026-11-18T09:06:00.000Z')).reason).toContain('(task other in list list-a)');
  });

  it('takes each task of that title for its copy when the start of the run is not a date', async () => {
    expect((await undoOld('2026-10-01T08:00:00Z', 'yesterday')).reason).toContain('(task other in list list-a)');
  });

  it('looks for the task when the run is of version 3.2.0, whose undo kept no progress', async () => {
    const { todo, journal } = await deleted();
    const record = journal.records.get(RUN_ID) as { version: number; changes: Array<{ undo: { data: Record<string, unknown>; keepsProgress?: boolean } }> };
    expect(record.version).toBe(2);
    record.version = 1;
    for (const { undo: step } of record.changes) {
      delete step.keepsProgress;
      delete step.data['stamp'];
    }
    await todo.graph.post('/me/todo/lists/list-a/tasks', { title: 'Send the report' });
    const copy = String(tasksIn(todo, 'list-a')[0]?.['id']);
    expect((await undo(listing(todo), journal, 0)).reason).toStartWith(
      `A task with the same title is in the list. An earlier undo of this delete can have been stopped, so the task can be there again already (task ${copy} in list list-a). This undo makes no second one.`
    );
    todo.tasks.delete(copy);
    expect((await undo(listing(todo), journal, 0)).status).toBe('undone');
  });

  it('works for a caller of the handler that keeps no progress', async () => {
    const todo = createSeededTodoStore();
    const data = { listId: 'list-b', copy: { fields: { title: 'Bare' }, steps: [], links: [], files: [] } };
    expect(await undoHandlers['recreate-todo-task']?.apply(todo.graph, data)).toEqual(ok({ now: { listId: 'list-b', taskId: 'task-1' } }));
  });
});
