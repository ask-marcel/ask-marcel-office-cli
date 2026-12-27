import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import { RUN_ID, runWrite } from '../../test-helpers/run-write.ts';
import { withItems } from '../../test-helpers/todo-scenarios.ts';
import type { TodoStoreFake } from '../../test-helpers/todo-store-fake.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * The undo of a moved task after an earlier undo that did not come to its end:
 * killed at any of its requests, a lost answer, or still at work. No undo makes
 * a second copy, and none loses the task.
 */

const START = Date.parse('2026-11-18T09:10:00.000Z');
const LOST: GraphError = { type: 'network_error', message: 'The answer was lost.' };
const REFUSED: GraphError = { type: 'api_error', status: 403, message: 'Access is denied.' };

type Page = { readonly value: ReadonlyArray<unknown>; readonly '@odata.nextLink'?: string };

// The store, which also lists the tasks of a list, each with the date it was made.
const listing = (todo: TodoStoreFake, pages?: (path: string) => Page | undefined): WriteGraph => ({
  ...todo.graph,
  get: async (path, headers) => {
    const list = /^\/me\/todo\/lists\/([^/?]+)\/tasks\?/.exec(path)?.[1];
    if (list === undefined) return todo.graph.get(path, headers);
    todo.calls.push(`GET ${path}`);
    return ok(pages?.(path) ?? { value: tasksOf(todo, list).map((task) => ({ createdDateTime: '2026-11-18T10:30:00Z', ...task })) });
  },
});

const tasksOf = (todo: TodoStoreFake, listId: string): ReadonlyArray<Record<string, unknown> & { readonly id: string }> =>
  [...todo.tasks.values()].filter((task) => task['listId'] === listId);

const idsIn = (todo: TodoStoreFake, listId: string): ReadonlyArray<string> => tasksOf(todo, listId).map((task) => task.id);

type Moved = { readonly todo: TodoStoreFake; readonly journal: RunJournalFake };

const moved = async (): Promise<Moved> => {
  const todo = createSeededTodoStore();
  await withItems(todo);
  const journal = createRunJournalFake();
  await runWrite(todo.graph, 'move-todo-task', { list: 'Tasks', taskId: 'task-a', to: 'Later' }, { journal });
  return { todo, journal };
};

const undo = async (graph: WriteGraph, journal: RunJournalFake, minutes: number): Promise<UndoReport['changes'][number]> => {
  const report = await undoRun({ journal, graph, handlers: undoHandlers, now: () => new Date(START + minutes * 60_000) }, RUN_ID, true);
  const change = report.ok ? report.value.changes[0] : undefined;
  if (change === undefined) throw new Error(JSON.stringify(report));
  return change;
};

const KILLED = 'killed';

// The graph of a process that is killed at the request number `at` (from 0), before or after Microsoft does it.
const killedAt = (graph: WriteGraph, at: number, when: 'before' | 'after'): { readonly graph: WriteGraph; readonly count: () => number } => {
  let count = 0;
  const step = async <T>(send: () => Promise<T>): Promise<T> => {
    const hit = count++ === at;
    if (hit && when === 'before') throw new Error(KILLED);
    const answer = await send();
    if (hit) throw new Error(KILLED);
    return answer;
  };
  return {
    graph: {
      ...graph,
      get: async (path, headers) => step(async () => graph.get(path, headers)),
      post: async (path, body) => step(async () => graph.post(path, body)),
      delete: async (path, options) => step(async () => graph.delete(path, options)),
      uploadAttachment: async (target, file) => step(async () => graph.uploadAttachment(target, file)),
    },
    count: () => count,
  };
};

const failing = (graph: WriteGraph, method: 'post' | 'delete', path: RegExp, done: boolean, error: GraphError = LOST): WriteGraph => ({
  ...graph,
  post: async (at, body) => {
    if (method !== 'post' || !path.test(at)) return graph.post(at, body);
    if (done) await graph.post(at, body);
    return err(error);
  },
  delete: async (at, options) => {
    if (method !== 'delete' || !path.test(at)) return graph.delete(at, options);
    if (done) await graph.delete(at, options);
    return err(error);
  },
});

const newTask = /^\/me\/todo\/lists\/list-a\/tasks$/;
const movedTask = /^\/me\/todo\/lists\/list-b\/tasks\/[^/]+$/;

const copiesOf = (todo: TodoStoreFake): ReadonlyArray<string> => [...idsIn(todo, 'list-a'), ...idsIn(todo, 'list-b')];

const byHand = (copy: string, original: string): string =>
  `An earlier undo of this move did not finish, and its copy can be there already (task ${copy} in list list-a). This undo makes no second copy. The moved task is task ${original} in list list-b. Look at the two tasks in To Do. If the copy is not complete, delete it and run this undo again. If it is complete, delete the moved task: then nothing is left to undo. If it is another task, move the task by hand.`;

describe('the undo of a moved task after an undo that was killed', () => {
  it('never makes a second copy and never loses the task, whatever request the first undo was killed at', async () => {
    const clean = await moved();
    const whole = killedAt(listing(clean.todo), -1, 'before');
    expect((await undo(whole.graph, clean.journal, 0)).status).toBe('undone');
    expect(whole.count()).toBeGreaterThan(15);
    const outcomes = new Set<string>();
    for (let at = 0; at < whole.count(); at += 1) {
      for (const when of ['before', 'after'] as const) {
        const { todo, journal } = await moved();
        expect(await undo(killedAt(listing(todo), at, when).graph, journal, 0).catch((error: Error) => error.message)).toBe(KILLED);
        for (const minutes of [1, 30, 31]) {
          outcomes.add((await undo(listing(todo), journal, minutes).catch(() => ({ status: 'closed' }))).status);
          expect([at, when, idsIn(todo, 'list-a').length <= 1, copiesOf(todo).length > 0]).toEqual([at, when, true, true]);
        }
        if (idsIn(todo, 'list-b').length === 0) expect([...todo.files.values()].filter((file) => file['taskId'] === copiesOf(todo)[0])).toHaveLength(2);
      }
    }
    expect(outcomes).toEqual(new Set(['closed', 'failed', 'missing', 'undone']));
  });

  it('ends the work when the copy is complete: it deletes the moved task and names the copy', async () => {
    const { todo, journal } = await moved();
    const first = failing(todo.graph, 'delete', movedTask, false);
    const kill: WriteGraph = { ...first, delete: async () => Promise.reject(new Error(KILLED)) };
    await undo(kill, journal, 0).catch(() => undefined);
    const [copy] = idsIn(todo, 'list-a');
    const second = await undo(listing(todo), journal, 0);
    expect([second.status, second.now]).toEqual(['undone', { listId: 'list-a', taskId: copy ?? '' }]);
    expect(copiesOf(todo)).toEqual([copy ?? '']);
  });

  it('says so when that delete fails, keeps both tasks, and a later undo ends the work', async () => {
    const { todo, journal } = await moved();
    await undo({ ...todo.graph, delete: async () => Promise.reject(new Error(KILLED)) }, journal, 0).catch(() => undefined);
    const [copy] = idsIn(todo, 'list-a');
    const [original] = idsIn(todo, 'list-b');
    const second = await undo(failing(todo.graph, 'delete', movedTask, false), journal, 0);
    expect([second.status, second.reason]).toEqual([
      'failed',
      `The task is back in its list (task ${copy} in list list-a), but the delete of the moved task (task ${original} in list list-b) failed: The answer was lost. Both stay for now. Run this undo again in some minutes: it deletes the moved task if it is still there.`,
    ]);
    expect(copiesOf(todo)).toHaveLength(2);
    expect((await undo(todo.graph, journal, 0)).status).toBe('undone');
    expect(copiesOf(todo)).toEqual([copy ?? '']);
  });

  it('names a copy that is not complete and changes nothing; when that copy is deleted, the undo runs again', async () => {
    const { todo, journal } = await moved();
    await undo({ ...todo.graph, uploadAttachment: async () => Promise.reject(new Error(KILLED)) }, journal, 0).catch(() => undefined);
    const [copy] = idsIn(todo, 'list-a');
    const [original] = idsIn(todo, 'list-b');
    const calls = todo.calls.length;
    const second = await undo(listing(todo), journal, 60);
    expect([second.status, second.reason]).toEqual(['failed', byHand(copy ?? '', original ?? '')]);
    expect(todo.calls.slice(calls).every((call) => call.startsWith('GET '))).toBe(true);
    todo.tasks.delete(copy ?? '');
    expect((await undo(listing(todo), journal, 61)).status).toBe('undone');
    expect([idsIn(todo, 'list-a').length, idsIn(todo, 'list-b').length]).toEqual([1, 0]);
  });

  it('shows the error when it cannot read the copy of the earlier undo', async () => {
    const { todo, journal } = await moved();
    await undo({ ...todo.graph, delete: async () => Promise.reject(new Error(KILLED)) }, journal, 0).catch(() => undefined);
    todo.failures.set(`GET /me/todo/lists/list-a/tasks/${idsIn(todo, 'list-a')[0]}`, LOST);
    expect(await undo(todo.graph, journal, 0)).toMatchObject({ status: 'failed', reason: 'The answer was lost.' });
    expect(copiesOf(todo)).toHaveLength(2);
  });
});

describe('the undo of a moved task when it is not known if the copy was made', () => {
  const killedAtCreate = async (made: boolean): Promise<Moved> => {
    const { todo, journal } = await moved();
    const at: WriteGraph = {
      ...todo.graph,
      post: async (path, body) => {
        if (made) await todo.graph.post(path, body);
        throw new Error(KILLED);
      },
    };
    await undo(at, journal, 0).catch(() => undefined);
    return { todo, journal };
  };

  it('waits 10 minutes when it finds no copy, because the first undo can still be at work, and then moves the task back', async () => {
    const { todo, journal } = await killedAtCreate(false);
    const reason =
      'An earlier undo of this move started less than 10 minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait 10 minutes, then run this undo again.';
    expect(await undo(listing(todo), journal, 9.99)).toMatchObject({ status: 'failed', reason });
    expect(await undo(listing(todo), journal, -9.99)).toMatchObject({ status: 'failed', reason });
    expect(idsIn(todo, 'list-a')).toEqual([]);
    expect((await undo(listing(todo), journal, 10)).status).toBe('undone');
    expect(copiesOf(todo)).toHaveLength(1);
  });

  it('names the copy that it finds by its title among the tasks that came after the move', async () => {
    const { todo, journal } = await killedAtCreate(true);
    const [copy] = idsIn(todo, 'list-a');
    const second = await undo(listing(todo), journal, 60);
    expect(second.reason).toBe(byHand(copy ?? '', idsIn(todo, 'list-b')[0] ?? ''));
    expect(idsIn(todo, 'list-a')).toHaveLength(1);
  });

  it('does not take an older task with the same title, or a new one with another title, for the copy', async () => {
    const { todo, journal } = await killedAtCreate(false);
    const pages = (): Page => ({
      value: [
        { id: 'old', title: 'Send the report', createdDateTime: '2026-11-01T08:00:00Z' },
        { id: 'new', title: 'Another', createdDateTime: '2026-11-18T11:00:00Z' },
        { id: 'bare' },
      ],
    });
    expect((await undo(listing(todo, pages), journal, 10)).status).toBe('undone');
  });

  it('takes a task with the same title and no date, or of the very time of the move, for the copy', async () => {
    const { todo, journal } = await killedAtCreate(false);
    const stamp = String(todo.tasks.get(idsIn(todo, 'list-b')[0] ?? '')?.['lastModifiedDateTime']);
    for (const task of [
      { id: 'bare', title: 'Send the report' },
      { id: 'bare', title: 'Send the report', createdDateTime: stamp },
    ]) {
      const page = (): Page => ({ value: [task] });
      expect((await undo(listing(todo, page), journal, 10)).reason).toContain('(task bare in list list-a)');
    }
  });

  it('looks in each page of the list', async () => {
    const { todo, journal } = await killedAtCreate(false);
    const pages = (path: string): Page =>
      path.endsWith('$skip=100')
        ? { value: [{ id: 'late', title: 'Send the report' }] }
        : { value: [], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/todo/lists/list-a/tasks?$top=100&$skip=100' };
    const second = await undo(listing(todo, pages), journal, 10);
    expect(second.reason).toContain('(task late in list list-a)');
    expect(todo.calls.slice(-2)).toEqual(['GET /me/todo/lists/list-a/tasks?$top=100', 'GET /me/todo/lists/list-a/tasks?$top=100&$skip=100']);
  });

  it('makes no copy when it cannot read the list, or a next page of it', async () => {
    const answers: ReadonlyArray<readonly [WriteGraph['get'], string]> = [
      [async () => err(LOST), 'The answer was lost.'],
      [async () => ok({ bogus: true }), 'Graph gave the tasks of a To Do list in a shape that this CLI cannot read.'],
      [
        async () => ok({ value: [], '@odata.nextLink': 'https://example.com/https://graph.microsoft.com/v1.0/me/todo/lists/list-a/tasks' }),
        'Graph gave the next page of a To Do list in a shape that this CLI cannot read.',
      ],
    ];
    for (const [get, reason] of answers) {
      const { todo, journal } = await killedAtCreate(false);
      const graph: WriteGraph = { ...todo.graph, get: async (path, headers) => (path.includes('/tasks?') ? get(path) : todo.graph.get(path, headers)) };
      expect(await undo(graph, journal, 60)).toMatchObject({ status: 'failed', reason });
      expect(idsIn(todo, 'list-a')).toEqual([]);
    }
  });

  it('waits after a lost answer of the create, which Microsoft can still do, and not after a refusal', async () => {
    const lost = await moved();
    expect(await undo(failing(lost.todo.graph, 'post', newTask, true), lost.journal, 0)).toMatchObject({ status: 'failed', reason: 'The answer was lost.' });
    expect((await undo(listing(lost.todo), lost.journal, 1)).reason).toStartWith('An earlier undo of this move started less than 10 minutes ago');
    expect((await undo(listing(lost.todo), lost.journal, 10)).reason).toStartWith('An earlier undo of this move did not finish');
    expect(idsIn(lost.todo, 'list-a')).toHaveLength(1);
    const refused = await moved();
    await undo(failing(refused.todo.graph, 'post', newTask, false, REFUSED), refused.journal, 0);
    expect((await undo(listing(refused.todo), refused.journal, 0)).status).toBe('undone');
  });
});

describe('the run journal of the undo of a moved task', () => {
  it('must take the start of the undo, or nothing is written to To Do', async () => {
    const { todo, journal } = await moved();
    const before = copiesOf(todo);
    const full: RunJournalFake = { ...journal, save: async () => err({ type: 'io_failed', message: 'the disk is full' }) };
    expect(await undo(todo.graph, full, 0)).toMatchObject({
      status: 'failed',
      reason: 'The run journal could not be written, so this undo did not start: the disk is full',
    });
    expect(copiesOf(todo)).toEqual(before);
  });

  it('is refused when a person edited the progress in it', async () => {
    const { todo, journal } = await moved();
    const record = journal.records.get(RUN_ID) as { changes: Array<Record<string, unknown>> };
    const [change] = record.changes;
    if (change !== undefined) change['undoProgress'] = { at: '2026-11-18T09:10:00.000Z', data: { copyId: '../x' } };
    expect((await undo(todo.graph, journal, 0)).reason).toStartWith('The run journal names an id that is not a Graph id');
    expect(idsIn(todo, 'list-a')).toEqual([]);
  });

  it('is not needed by a caller of the handler that keeps no progress', async () => {
    const { todo, journal } = await moved();
    const record = journal.records.get(RUN_ID) as { changes: Array<{ undo: { data: Record<string, unknown> } }> };
    const answer = await undoHandlers['move-todo-task-back']?.apply(todo.graph, record.changes[0]?.undo.data ?? {});
    expect(answer).toEqual(ok({ now: { listId: 'list-a', taskId: idsIn(todo, 'list-a')[0] ?? '' } }));
  });
});
