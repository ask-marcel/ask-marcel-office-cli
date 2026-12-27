import { afterAll, describe, expect, it } from 'bun:test';
import { mkdtempSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { createRunJournal } from '@ask-marcel/office-core/infra/run-journal-files.ts';
import { createRunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { parseRunId } from '@ask-marcel/office-core/domain/run-id.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { RunJournal } from '@ask-marcel/office-core/use-cases/ports/run-journal.ts';
import { RUN_ID, runWrite } from '../../test-helpers/run-write.ts';
import type { TodoStoreFake } from '../../test-helpers/todo-store-fake.ts';
import { createSeededTodoStore } from '../../test-helpers/todo-store-fake.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * Two undos of one move at the same time, with the journal on a real disk, in
 * many orders: the requests of the two take turns by a repeatable random row.
 */

const root = mkdtempSync(join(tmpdir(), 'two-undos-'));
afterAll(() => rmSync(root, { recursive: true, force: true }));

const START = Date.parse('2026-11-18T09:10:00.000Z');
const ERRORS: ReadonlyArray<GraphError | undefined> = [
  undefined,
  { type: 'api_error', status: 503, message: 'Try later.' },
  { type: 'api_error', status: 403, message: 'Refused.' },
  { type: 'network_error', message: 'The answer was lost.' },
];

const randomFrom = (seed: number): (() => number) => {
  let state = seed + 1;
  return () => {
    state = (state * 48_271) % 2_147_483_647;
    return state / 2_147_483_647;
  };
};

const turnsOf = async (random: () => number): Promise<void> => {
  for (let turns = Math.floor(random() * 12); turns > 0; turns -= 1) await Promise.resolve();
  if (random() < 0.2) await new Promise((resolve) => setImmediate(resolve));
};

const slow = (graph: WriteGraph, random: () => number, firstDelete: GraphError | undefined): WriteGraph => {
  let deletes = 0;
  const wait = async <T>(send: () => Promise<T>): Promise<T> => {
    await turnsOf(random);
    const answer = await send();
    await turnsOf(random);
    return answer;
  };
  return {
    ...graph,
    get: async (path, headers) => wait(async () => graph.get(path, headers)),
    post: async (path, body) => wait(async () => graph.post(path, body)),
    delete: async (path, options) => wait(async () => (firstDelete !== undefined && deletes++ === 0 ? err(firstDelete) : graph.delete(path, options))),
  };
};

const movedOnDisk = async (seed: number): Promise<{ readonly todo: TodoStoreFake; readonly journal: () => RunJournal; readonly folder: string }> => {
  const todo = createSeededTodoStore();
  const made = createRunJournalFake();
  await runWrite(todo.graph, 'move-todo-task', { list: 'Tasks', taskId: 'task-a', to: 'Later' }, { journal: made });
  const folder = join(root, `${seed}`);
  const journal = (): RunJournal => createRunJournal(folder, createNodeFileSystem());
  const runId = parseRunId(RUN_ID);
  if (runId.ok) await journal().save(runId.value, made.records.get(RUN_ID));
  return { todo, journal, folder };
};

const undo = async (graph: WriteGraph, journal: RunJournal, minutes = 0): Promise<UndoReport['changes'][number]['status'] | 'closed'> => {
  const report = await undoRun({ journal, graph, handlers: undoHandlers, now: () => new Date(START + minutes * 60_000) }, RUN_ID, true);
  return report.ok ? (report.value.changes[0]?.status ?? 'closed') : 'closed';
};

const count = (todo: TodoStoreFake, listId: string): number => [...todo.tasks.values()].filter((task) => task['listId'] === listId).length;

describe('two undos of one move at the same time', () => {
  it('never lose the task and never make two copies, and a later undo ends the work', async () => {
    for (let seed = 0; seed < 240; seed += 1) {
      const { todo, journal, folder } = await movedOnDisk(seed);
      const random = randomFrom(seed);
      const graph = slow(todo.graph, random, ERRORS[seed % ERRORS.length]);
      const both = await Promise.all([
        undo(graph, journal()),
        (async () => {
          await turnsOf(random);
          return undo(graph, journal());
        })(),
      ]);
      expect([seed, both.filter((status) => status === 'undone').length <= 1, count(todo, 'list-a')]).toEqual([seed, true, 1]);
      await undo(todo.graph, journal(), 20);
      expect([seed, count(todo, 'list-a'), count(todo, 'list-b')]).toEqual([seed, 1, 0]);
      expect(readdirSync(folder)).toEqual([`${RUN_ID}.json`]);
    }
  }, 60_000);
});
