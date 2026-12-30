import { afterAll, describe, expect, it } from 'bun:test';
import { mkdtempSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { runRegistryCommand } from '@ask-marcel/office-core/composition/run-registry-command.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { createRunJournal } from '@ask-marcel/office-core/infra/run-journal-files.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { RunJournal, WorkNote } from '@ask-marcel/office-core/use-cases/ports/run-journal.ts';
import { tasksIn, withItems } from '../../test-helpers/todo-scenarios.ts';
import type { TodoStoreFake } from '../../test-helpers/todo-store-fake.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { commands, undoHandlers } from './write-commands.ts';

/*
 * The command that moves a task, after a run of it that was killed at any of its
 * requests or of its notes, with the run journal on a real disk. No run makes a
 * second copy, and none loses the task.
 */

const root = mkdtempSync(join(tmpdir(), 'move-stopped-'));
afterAll(() => rmSync(root, { recursive: true, force: true }));

const KILLED = 'killed';
const LOST: GraphError = { type: 'network_error', message: 'The answer was lost.' };
const REFUSED: GraphError = { type: 'api_error', status: 403, message: 'Access is denied.' };
const START = Date.parse('2026-11-18T09:10:00.000Z');
const ORIGINAL = '/me/todo/lists/list-a/tasks/task-a';

type World = { readonly todo: TodoStoreFake; readonly folder: string; readonly journal: RunJournal };

const world = async (): Promise<World> => {
  const todo = createSeededTodoStore();
  todo.lists.set('list-c', { id: 'list-c', displayName: 'Someday' });
  await withItems(todo);
  const folder = mkdtempSync(join(root, 'w-'));
  return { todo, folder, journal: createRunJournal(folder, createNodeFileSystem()) };
};

let suffix = 0;

const move = async (graph: WriteGraph, journal: RunJournal, minutes = 0, to = 'Later'): Promise<Record<string, unknown>> => {
  const command = commands['move-todo-task'];
  if (command === undefined) throw new Error('no command');
  const runs = { journal, now: () => new Date(START + minutes * 60_000), randomSuffix: () => (++suffix).toString(16).padStart(8, '0') };
  const deps = { graph, fs: createFileSystemFake(), commandPackage: { registry: commands, binName: 'ask-marcel-office-write' }, runs };
  const result = await runRegistryCommand(deps, { name: 'move-todo-task', command, params: { list: 'Tasks', taskId: 'task-a', to }, surface: 'cli', dryRun: false });
  return result.ok ? (result.value as Record<string, unknown>) : { error: result.error };
};

const messageOf = (run: Record<string, unknown>): string => (run['error'] as { message?: string } | undefined)?.message ?? '';

const undo = async ({ todo, journal }: World, run: Record<string, unknown>): Promise<UndoReport['changes'][number]['status'] | undefined> => {
  const report = await undoRun({ journal, graph: todo.graph, handlers: undoHandlers, now: () => new Date(START) }, String(run['runId']), true);
  return report.ok ? report.value.changes[0]?.status : undefined;
};

// A run that is killed at the step number `at` (from 0), before or after it is done: each request and each note is a step.
const killedAt = ({ todo, journal }: World, at: number, when: 'before' | 'after'): { readonly graph: WriteGraph; readonly journal: RunJournal; readonly count: () => number } => {
  let count = 0;
  const step = async <T>(act: () => Promise<T>): Promise<T> => {
    const hit = count++ === at;
    if (hit && when === 'before') throw new Error(KILLED);
    const answer = await act();
    if (hit) throw new Error(KILLED);
    return answer;
  };
  const { graph } = todo;
  const stepped = (note: WorkNote): WorkNote => ({ ...note, keep: async (data) => step(async () => note.keep(data)), end: async () => step(async () => note.end()) });
  return {
    graph: {
      ...graph,
      get: async (path, headers) => step(async () => graph.get(path, headers)),
      post: async (path, body) => step(async () => graph.post(path, body)),
      delete: async (path, options) => step(async () => graph.delete(path, options)),
      uploadAttachment: async (target, file) => step(async () => graph.uploadAttachment(target, file)),
    },
    journal: {
      ...journal,
      work: async (key, task) => (journal.work === undefined ? err({ type: 'io_failed', message: 'x' }) : journal.work(key, async (note) => task(stepped(note)))),
    },
    count: () => count,
  };
};

const counts = (todo: TodoStoreFake): ReadonlyArray<number> => ['list-a', 'list-b', 'list-c'].map((list) => tasksIn(todo, list).length);

const dying = async (): Promise<never> => Promise.reject(new Error(KILLED));

// A run that made the full copy and was killed at the delete of the original.
const killedAtDelete = async (): Promise<World & { readonly copy: string }> => {
  const made = await world();
  await move({ ...made.todo.graph, delete: dying }, made.journal).catch(() => undefined);
  return { ...made, copy: String(tasksIn(made.todo, 'list-b')[0]?.['id']) };
};

const found = (copy: string, list = 'list-b'): string =>
  `An earlier move of this task did not finish, and its copy can be there already (task ${copy} in list ${list}). This command changed nothing. The task is still there as task task-a in list list-a. Look at the two tasks in To Do. If the copy is not complete, delete it and run this command again. If it is complete, delete the other one: then the task is moved. If it is another task, move the task by hand.`;

describe('a move that was killed, and is run again', () => {
  it('makes no second copy and does not lose the task, whatever step the first run was killed at', async () => {
    const clean = await world();
    const whole = killedAt(clean, -1, 'before');
    expect(await move(whole.graph, whole.journal)).toMatchObject({ done: 1 });
    expect(readdirSync(clean.folder)).toHaveLength(1);
    expect(whole.count()).toBeGreaterThan(20);
    const ends = new Set<string>();
    for (let at = 0; at < whole.count(); at += 1) {
      for (const when of ['before', 'after'] as const) {
        const one = await world();
        const first = killedAt(one, at, when);
        expect(await move(first.graph, first.journal).catch((error: Error) => error.message)).toBe(KILLED);
        for (const minutes of [1, 30, 31]) {
          await move(one.todo.graph, one.journal, minutes);
          const [left = 0, there = 0] = counts(one.todo);
          expect([at, when, left + there > 0, there <= 1]).toEqual([at, when, true, true]);
        }
        ends.add(counts(one.todo).join(' '));
      }
    }
    expect(ends).toEqual(new Set(['0 1 0', '1 1 0']));
  });

  it('makes no second copy when the task was changed after the first run was killed, whatever step it was killed at', async () => {
    const whole = killedAt(await world(), -1, 'before');
    await move(whole.graph, whole.journal);
    for (const change of [{ importance: 'high' }, { title: 'Send the new report' }]) {
      for (let at = 0; at < whole.count(); at += 1) {
        for (const when of ['before', 'after'] as const) {
          const one = await world();
          const first = killedAt(one, at, when);
          await move(first.graph, first.journal).catch(() => undefined);
          one.todo.edit('task-a', change);
          for (const minutes of [1, 30, 31]) await move(one.todo.graph, one.journal, minutes);
          expect([change, at, when, ['0 1 0', '1 1 0'].includes(counts(one.todo).join(' '))]).toEqual([change, at, when, true]);
        }
      }
    }
  }, 30_000);

  it('ends the work when the copy is complete, with a run that the undo reverses', async () => {
    const one = await killedAtDelete();
    const calls = one.todo.calls.length;
    const run = await move(one.todo.graph, one.journal);
    expect(run).toMatchObject({ done: 1, changes: [{ after: { listId: 'list-b', taskId: one.copy } }] });
    expect(one.todo.calls.slice(calls).filter((call) => !call.startsWith('GET '))).toEqual([`DELETE ${ORIGINAL}`]);
    expect(counts(one.todo)).toEqual([0, 1, 0]);
    expect(await undo(one, run)).toBe('undone');
    expect(counts(one.todo)).toEqual([1, 0, 0]);
  });

  it('names both tasks when the copy is not complete, and moves the task when that copy is deleted', async () => {
    const one = await world();
    await move({ ...one.todo.graph, uploadAttachment: dying }, one.journal).catch(() => undefined);
    const copy = String(tasksIn(one.todo, 'list-b')[0]?.['id']);
    expect(messageOf(await move(one.todo.graph, one.journal, 5))).toBe(
      'An earlier move of this task started less than 10 minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait 10 minutes, then run this command again.'
    );
    expect((await move(one.todo.graph, one.journal, 10))['error']).toMatchObject({ code: 'todo_move_not_finished', message: found(copy) });
    one.todo.tasks.delete(copy);
    expect(await move(one.todo.graph, one.journal, 11)).toMatchObject({ done: 1 });
    expect(counts(one.todo)).toEqual([0, 1, 0]);
  });

  it('names both tasks when the task changed after the copy, or when it is to go to another list now', async () => {
    const changed = await killedAtDelete();
    changed.todo.edit('task-a', { title: 'Send the report', importance: 'high' });
    expect(messageOf(await move(changed.todo.graph, changed.journal, 10))).toBe(found(changed.copy));
    const other = await killedAtDelete();
    expect(messageOf(await move(other.todo.graph, other.journal, 10, 'Someday'))).toBe(found(other.copy));
    expect([counts(changed.todo), counts(other.todo)]).toEqual([
      [1, 1, 0],
      [1, 1, 0],
    ]);
    other.todo.tasks.delete(other.copy);
    expect(await move(other.todo.graph, other.journal, 10, 'Someday')).toMatchObject({ done: 1 });
    expect(counts(other.todo)).toEqual([0, 0, 1]);
  });

  it('ends the work after a delete with no answer', async () => {
    const one = await world();
    expect((await move({ ...one.todo.graph, delete: async () => err(LOST) }, one.journal))['error']).toMatchObject({ code: 'todo_move_failed' });
    expect(counts(one.todo)).toEqual([1, 1, 0]);
    expect(await move(one.todo.graph, one.journal)).toMatchObject({ done: 1 });
    expect(counts(one.todo)).toEqual([0, 1, 0]);
  });
});

describe('the note of a move', () => {
  it('is gone when Microsoft refused the delete and the copy is deleted again, and stays when that copy stays', async () => {
    const one = await world();
    await move({ ...one.todo.graph, delete: async (path) => (path === ORIGINAL ? err(REFUSED) : one.todo.graph.delete(path)) }, one.journal);
    expect([counts(one.todo), readdirSync(one.folder)]).toEqual([[1, 0, 0], []]);
    await move({ ...one.todo.graph, delete: async () => err(REFUSED) }, one.journal);
    expect([counts(one.todo), readdirSync(one.folder).length]).toEqual([[1, 1, 0], 1]);
    expect(await move(one.todo.graph, one.journal)).toMatchObject({ done: 1 });
    expect(counts(one.todo)).toEqual([0, 1, 0]);
  });

  it('must be written before the copy, or the task is not moved', async () => {
    const one = await world();
    const full: RunJournal = {
      ...one.journal,
      work: async (key, task) =>
        createRunJournal(one.folder, { ...createNodeFileSystem(), writeTextAtomic: async () => err({ type: 'io_failed', message: 'the disk is full' }) }).work?.(key, task) ??
        err({ type: 'io_failed', message: 'x' }),
    };
    expect(messageOf(await move(one.todo.graph, full))).toBe('The run journal could not be written, so this command did not start: the disk is full');
    expect(counts(one.todo)).toEqual([1, 0, 0]);
  });

  it('lets one of two moves of the same task work at a time', async () => {
    const one = await world();
    const [first, second] = await Promise.all([move(one.todo.graph, one.journal), move(one.todo.graph, one.journal)]);
    expect([messageOf(first), messageOf(second)].filter((message) => message !== '')).toHaveLength(1);
    expect(counts(one.todo)).toEqual([0, 1, 0]);
  });
});
