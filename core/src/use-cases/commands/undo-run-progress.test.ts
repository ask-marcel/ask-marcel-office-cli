import { describe, expect, it } from 'bun:test';
import { err, ok } from '../../domain/result.ts';
import type { RunJournalFake } from '../../test-helpers/run-journal-fake.ts';
import { createRunJournalFake } from '../../test-helpers/run-journal-fake.ts';
import { fakeWriteGraph } from '../../test-helpers/write-graph-fake.ts';
import type { RunRecord } from './record-run.ts';
import { recordRun } from './record-run.ts';
import type { UndoHandler, UndoReport } from './undo-run.ts';
import { undoRun } from './undo-run.ts';

/*
 * An undo of more than one write keeps how far it is in the run journal, so
 * the next undo of the run finds what a killed undo left.
 */

const RUN = '20261118T090507Z-0a1b2c3d';
const FIRST = new Date('2026-11-19T10:00:00.000Z');
const LATER = new Date('2026-11-19T11:00:00.000Z');

const moved = (id: string): RunRecord['changes'][number] => ({ action: 'move-widget', target: `/widgets/${id}`, before: {}, after: {}, undo: { kind: 'back', data: { id } } });

const seeded = (): RunJournalFake => {
  const journal = createRunJournalFake();
  journal.records.set(RUN, { version: 1, runId: RUN, command: 'move-widget', startedAt: '2026-11-18T09:05:07.250Z', changes: [moved('w1'), moved('w2')] });
  return journal;
};

const undo = async (journal: RunJournalFake, now: Date, apply: UndoHandler['apply']): Promise<UndoReport['changes'] | undefined> => {
  const report = await undoRun({ journal, graph: fakeWriteGraph(), handlers: { back: { check: async () => ok('ready'), apply } }, now: () => now }, RUN, true);
  return report.ok ? report.value.changes : undefined;
};

const changesOf = (journal: RunJournalFake): RunRecord['changes'] => (journal.records.get(RUN) as RunRecord).changes;

describe('the progress of an undo', () => {
  it('is in the journal at once, with its time and only on its own change, and the next undo gets it back', async () => {
    const journal = seeded();
    const killed = undo(journal, FIRST, async (_graph, _data, progress) => {
      await progress?.keep({ copyId: 'w3' });
      throw new Error('killed');
    });
    await expect(killed).rejects.toThrow('killed');
    const kept = { at: FIRST.toISOString(), data: { copyId: 'w3' } };
    expect(changesOf(journal)).toEqual([moved('w1'), { ...moved('w2'), undoProgress: kept }]);
    const seen: unknown[] = [];
    const outcomes = await undo(journal, LATER, async (_graph, data, progress) => {
      seen.push([data['id'], progress?.kept, progress !== undefined && 'kept' in progress, progress?.now()]);
      return ok(undefined);
    });
    expect(outcomes?.map((one) => one.status)).toEqual(['undone', 'undone']);
    expect(seen).toEqual([
      ['w2', kept, true, LATER],
      ['w1', undefined, false, LATER],
    ]);
  });

  it('of each change stays in the journal when the run is recorded as undone', async () => {
    const journal = seeded();
    await undo(journal, FIRST, async (_graph, data, progress) => {
      const saved = await progress?.keep({ of: data['id'] });
      return saved?.ok === true ? ok(undefined) : ok('not kept');
    });
    const at = FIRST.toISOString();
    expect(changesOf(journal)).toEqual([
      { ...moved('w1'), undoProgress: { at, data: { of: 'w1' } }, undoneAt: at },
      { ...moved('w2'), undoProgress: { at, data: { of: 'w2' } }, undoneAt: at },
    ]);
  });

  it('is complete only for a change whose undo has kept it since the run', async () => {
    const journal = seeded();
    const [first = moved('w1'), second = moved('w2')] = changesOf(journal);
    const record = journal.records.get(RUN) as RunRecord;
    journal.records.set(RUN, { ...record, version: 2, changes: [{ ...first, undo: { ...first.undo, keepsProgress: true } }, second] });
    const seen: unknown[] = [];
    await undo(journal, FIRST, async (_graph, data, progress) => {
      seen.push([data['id'], progress?.complete]);
      return ok(undefined);
    });
    expect(seen).toEqual([
      ['w2', false],
      ['w1', true],
    ]);
  });
});

describe('the record of a run', () => {
  const versionOf = async (...keepsProgress: ReadonlyArray<boolean | undefined>): Promise<number> => {
    const journal = createRunJournalFake();
    const changes = keepsProgress.map((keeps, index) => {
      const change = moved(`w${index}`);
      return keeps === undefined ? change : { ...change, undo: { ...change.undo, keepsProgress: keeps } };
    });
    const plan = { changes: [], apply: async () => ok({ value: {}, changes }) };
    await recordRun({ journal, now: () => FIRST, randomSuffix: () => '0a1b2c3d' }, 'move-widget', ok(plan));
    return ([...journal.records.values()][0] as RunRecord).version;
  };

  it('has version 2 when the undo of one of its changes keeps its progress, and version 1 when none does', async () => {
    expect([await versionOf(undefined, true), await versionOf(true, undefined), await versionOf(undefined, false)]).toEqual([2, 2, 1]);
  });

  it('is not written again by an undo that reversed nothing', async () => {
    const journal = seeded();
    const saves: unknown[] = [];
    const counted: RunJournalFake = {
      ...journal,
      save: async (runId, record) => {
        saves.push(record);
        return journal.save(runId, record);
      },
    };
    await undo(counted, FIRST, async () => err({ type: 'network_error', message: 'x' }));
    expect(saves).toEqual([]);
    await undo(counted, FIRST, async () => ok(undefined));
    expect(saves).toHaveLength(1);
  });

  it('comes with the start of the run, for a change that kept no date of its own', async () => {
    const seen: unknown[] = [];
    await undo(seeded(), FIRST, async (_graph, _data, progress) => {
      seen.push(progress?.ranAt);
      return ok(undefined);
    });
    expect(seen).toEqual(['2026-11-18T09:05:07.250Z', '2026-11-18T09:05:07.250Z']);
  });
});
