import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { RunJournalFake } from '@ask-marcel/office-core/test-helpers/run-journal-fake.ts';
import type { UndoReport } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import { undoRun } from '@ask-marcel/office-core/use-cases/commands/undo-run.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';
import type { World } from '../../test-helpers/made-again-worlds.ts';
import { WORLDS } from '../../test-helpers/made-again-worlds.ts';
import { RUN_ID } from '../../test-helpers/run-write.ts';
import { undoHandlers } from './write-commands.ts';

/*
 * The undo of a deleted thing after an earlier undo that did not come to its
 * end: killed at any of its requests or saves, or still at work. For each kind
 * of thing, no undo makes it a second time.
 */

const START = Date.parse('2026-11-18T09:10:00.000Z');
const KILLED = 'killed';
const LOST: GraphError = { type: 'network_error', message: 'The answer was lost.' };

const undo = async (graph: WriteGraph, journal: RunJournalFake, minutes: number): Promise<UndoReport['changes'][number]> => {
  const report = await undoRun({ journal, graph, handlers: undoHandlers, now: () => new Date(START + minutes * 60_000) }, RUN_ID, true);
  const change = report.ok ? report.value.changes[0] : undefined;
  if (change === undefined) throw new Error('closed');
  return change;
};

type Steps = { readonly graph: WriteGraph; readonly journal: RunJournalFake; readonly count: () => number };

// The requests and the saves of an undo that is killed at the step number `at` (from 0), before or after it is done.
const killedAt = ({ graph, journal }: World, at: number, when: 'before' | 'after'): Steps => {
  let count = 0;
  const step = async <T>(act: () => Promise<T>): Promise<T> => {
    const hit = count++ === at;
    if (hit && when === 'before') throw new Error(KILLED);
    const answer = await act();
    if (hit) throw new Error(KILLED);
    return answer;
  };
  return {
    graph: {
      ...graph,
      get: async (path, headers) => step(async () => graph.get(path, headers)),
      post: async (path, body) => step(async () => graph.post(path, body)),
      patch: async (path, body, options) => step(async () => graph.patch(path, body, options)),
      uploadAttachment: async (target, file) => step(async () => graph.uploadAttachment(target, file)),
    },
    journal: { ...journal, save: async (runId, record) => step(async () => journal.save(runId, record)) },
    count: () => count,
  };
};

// The world with a graph whose request that makes the thing does `act` in its place.
const making = (world: World, act: (make: () => Promise<unknown>) => Promise<never>): WriteGraph => ({
  ...world.graph,
  post: async (path, body) => act(async () => world.graph.post(path, body)),
  uploadAttachment: async (target, file) => act(async () => world.graph.uploadAttachment(target, file)),
});

const killedInside = async (world: World): Promise<World> => {
  await undo(
    making(world, async () => Promise.reject(new Error(KILLED))),
    world.journal,
    0
  ).catch(() => undefined);
  return world;
};

type Record320 = { version: number; startedAt: string; changes: Array<{ undo: { keepsProgress?: boolean } }> };

// The journal as version 3.2.0 wrote it: no word on the progress of an undo.
const asOld = (world: World): World => {
  const record = world.journal.records.get(RUN_ID) as Record320;
  record.version = 1;
  for (const change of record.changes) delete change.undo.keepsProgress;
  return world;
};

const partsOf = (kind: string): { readonly noun: string; readonly place: string; readonly other: string } => {
  const at = kind.indexOf(' in ');
  const noun = kind.slice(0, at);
  const other = noun === 'file' ? 'save it, take it away, run this undo again, and attach it again' : 'give it another name, run this undo again, and give it its name back';
  return { noun, place: kind.slice(at + 4), other };
};

const rest = (kind: string, id: string): string => {
  const { noun, place, other } = partsOf(kind);
  return `the ${noun} can be there again already (${noun} ${id} in ${place}). This undo makes no second one. Look at it. If it is complete, nothing is left to undo. If it is not complete, delete it and run this undo again. If it is another ${noun}, ${other}.`;
};

const known = (kind: string, id: string): string => `An earlier undo of this change did not finish, and ${rest(kind, id)}`;
const unknown = (kind: string, id: string): string =>
  `A ${partsOf(kind).noun} with the same name is there. An earlier undo of this change can have been stopped, so ${rest(kind, id)}`;

for (const [kind, deleted] of Object.entries(WORLDS)) {
  describe(`the undo of a deleted ${kind}`, () => {
    it('never makes it a second time, whatever request or save the first undo was killed at', async () => {
      const whole = await deleted();
      const steps = killedAt(whole, -1, 'before');
      expect((await undo(steps.graph, steps.journal, 0)).status).toBe('undone');
      expect(whole.there()).toHaveLength(1);
      const outcomes = new Set<string>();
      for (let at = 0; at < steps.count(); at += 1) {
        for (const when of ['before', 'after'] as const) {
          const world = await deleted();
          const first = killedAt(world, at, when);
          expect(await undo(first.graph, first.journal, 0).catch((error: Error) => error.message)).toBe(KILLED);
          for (const minutes of [1, 30, 31]) {
            const next = await undo(world.graph, world.journal, minutes).catch(() => ({ status: 'closed' }));
            outcomes.add(next.status);
            const there = world.there().length;
            expect([at, when, there <= 1, next.status !== 'undone' || there === 1]).toEqual([at, when, true, true]);
          }
          expect([at, when, world.there().length]).toEqual([at, when, 1]);
        }
      }
      expect(outcomes).toEqual(new Set(['closed', 'failed', 'undone']));
    });

    it('only names it when the first undo made all of it, and makes it again when it is gone since', async () => {
      const world = await deleted();
      const { journal } = world;
      const lastSave: RunJournalFake = {
        ...journal,
        save: async (runId, record) => (JSON.stringify(record).includes('undoneAt') ? Promise.reject(new Error(KILLED)) : journal.save(runId, record)),
      };
      await undo(world.graph, lastSave, 0).catch(() => undefined);
      const [id = ''] = world.there();
      const second = await undo(world.graph, lastSave, 0).catch((error: Error) => error.message);
      expect([second, world.there()]).toEqual([KILLED, [id]]);
      world.drop(id);
      const last = await undo(world.graph, journal, 0);
      expect(last.status).toBe('undone');
      expect(Object.values(last.now as object)).toContain(world.there()[0]);
      expect(world.there()).toHaveLength(1);
    });

    it('waits while the first undo can still be at work, then names what it made', async () => {
      const world = await deleted();
      const lateDone = making(world, async (make) => {
        await make();
        throw new Error(KILLED);
      });
      await undo(lateDone, world.journal, 0).catch(() => undefined);
      expect((await undo(world.graph, world.journal, 9)).reason).toBe(
        'An earlier undo of this change started less than 10 minutes ago, and Microsoft can still be at work on it. Nothing changed now. Wait 10 minutes, then run this undo again.'
      );
      const [id = ''] = world.there();
      expect((await undo(world.graph, world.journal, 10)).reason).toBe(known(kind, id));
    });

    it('waits after a lost answer, and looks at once after a refusal', async () => {
      const lost = await deleted();
      expect(
        (
          await undo(
            making(lost, async () => err(LOST) as never),
            lost.journal,
            0
          )
        ).reason
      ).toBe('The answer was lost.');
      expect((await undo(lost.graph, lost.journal, 1)).reason).toStartWith('An earlier undo of this change started less than 10 minutes ago');
      const refused = await deleted();
      const no: GraphError = { type: 'api_error', status: 403, message: 'No.' };
      expect(
        (
          await undo(
            making(refused, async () => err(no) as never),
            refused.journal,
            0
          )
        ).reason
      ).toBe('No.');
      expect((await undo(refused.graph, refused.journal, 1)).status).toBe('undone');
      expect(refused.there()).toHaveLength(1);
    });

    it('of a run of version 3.2.0 names a thing of the same name that can be its copy, and else makes it', async () => {
      const twice = asOld(await deleted());
      const before = structuredClone(twice.journal.records.get(RUN_ID));
      expect((await undo(twice.graph, twice.journal, 0)).status).toBe('undone');
      twice.journal.records.set(RUN_ID, before);
      const [id = ''] = twice.there();
      expect((await undo(twice.graph, twice.journal, 60)).reason).toBe(unknown(kind, id));
      expect(twice.there()).toEqual([id]);
    });

    it('makes nothing when it cannot read the list', async () => {
      for (const [answer, reason] of [
        [err(LOST), 'The answer was lost.'],
        [{ ok: true, value: { bogus: true } }, 'in a shape that this CLI cannot read.'],
        [{ ok: true, value: { value: [], '@odata.nextLink': 'https://example.com/v1.0/me' } }, 'in a shape that this CLI cannot read.'],
      ] as const) {
        const world = await killedInside(await deleted());
        const graph: WriteGraph = { ...world.graph, get: async (path, headers) => (path === world.list ? answer : world.graph.get(path, headers)) };
        const next = await undo(graph, world.journal, 60);
        expect(next).toMatchObject({ status: 'failed', reason: expect.stringContaining(reason) });
        expect(world.there()).toEqual([]);
      }
    });
  });
}

describe('the undo of a deleted thing with a date', () => {
  it('passes over a thing of the same name that is more than one day older than the run', async () => {
    for (const [kind, deleted] of Object.entries(WORLDS).filter(([name]) => !name.startsWith('bucket'))) {
      for (const key of ['createdDateTime', 'lastModifiedDateTime']) {
        const old = asOld(await deleted());
        old.more.push({ id: 'old', [key]: '2026-11-17T09:05:06Z' });
        expect([kind, (await undo(old.graph, old.journal, 0)).status]).toEqual([kind, 'undone']);
        const near = asOld(await deleted());
        near.more.push({ id: 'near', [key]: '2026-11-17T09:05:08Z' });
        expect((await undo(near.graph, near.journal, 0)).reason).toBe(unknown(kind, 'near'));
      }
    }
  });
});

describe('the undo of a deleted Planner task', () => {
  const deleted = WORLDS['task in plan plan-1'] ?? (async () => Promise.reject(new Error('no world')));

  it('names a task that is there without its details, and makes it again when that one is deleted', async () => {
    const world = await deleted();
    await undo({ ...world.graph, patch: async () => Promise.reject(new Error(KILLED)) }, world.journal, 0).catch(() => undefined);
    const [id = ''] = world.there();
    expect((await undo(world.graph, world.journal, 60)).reason).toBe(known('task in plan plan-1', id));
    world.drop(id);
    expect(await undo(world.graph, world.journal, 60)).toMatchObject({ status: 'undone', now: { taskId: world.there()[0] } });
  });

  it('does not take a task whose details were refused for a complete one', async () => {
    const world = await deleted();
    const { journal } = world;
    const saves: string[] = [];
    const watched: RunJournalFake = {
      ...journal,
      save: async (runId, record) => {
        saves.push(JSON.stringify(record).replace(/^.*"undoProgress":/, ''));
        return journal.save(runId, record);
      },
    };
    const refused = await undo({ ...world.graph, patch: async () => err(LOST) }, watched, 0);
    expect(refused).toMatchObject({ status: 'undone', now: { details: 'not written: The answer was lost.' } });
    expect(saves.some((save) => save.includes('"full":false'))).toBe(true);
    expect(saves.some((save) => save.includes('"full":true'))).toBe(false);
  });
});
