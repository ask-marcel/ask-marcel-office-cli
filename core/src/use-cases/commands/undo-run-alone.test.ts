import { describe, expect, it } from 'bun:test';
import { err, ok } from '../../domain/result.ts';
import type { RunJournalFake } from '../../test-helpers/run-journal-fake.ts';
import { createRunJournalFake } from '../../test-helpers/run-journal-fake.ts';
import { fakeWriteGraph } from '../../test-helpers/write-graph-fake.ts';
import type { RunJournal, RunLockError } from '../ports/run-journal.ts';
import { undoRun } from './undo-run.ts';

/* An undo that writes has the run for itself; a preview does not need it. */

const RUN = '20261118T090507Z-0a1b2c3d';
const NOW = new Date('2026-11-19T10:00:00.000Z');

const change = { action: 'make-widget', target: '/widgets', before: {}, after: {}, undo: { kind: 'back', data: {} } };

const seeded = (): RunJournalFake => {
  const journal = createRunJournalFake();
  journal.records.set(RUN, { version: 1, runId: RUN, command: 'make-widget', startedAt: '2026-11-18T09:05:07.250Z', changes: [change] });
  return journal;
};

const undo = async (journal: RunJournal, apply: boolean, applied: string[] = []): ReturnType<typeof undoRun> =>
  undoRun(
    {
      journal,
      graph: fakeWriteGraph(),
      now: () => NOW,
      handlers: {
        back: {
          check: async () => ok('ready'),
          apply: async () => {
            applied.push('applied');
            return ok(undefined);
          },
        },
      },
    },
    RUN,
    apply
  );

const refusing = (error: RunLockError): RunJournal => ({ ...seeded(), exclusively: async () => err(error) });

describe('an undo that writes', () => {
  it('changes nothing while another undo of the run is at work, and says which file that is', async () => {
    const applied: string[] = [];
    expect(await undo(refusing({ type: 'busy', file: 'runs/x.1.lock' }), true, applied)).toEqual(
      err({
        code: 'undo_running',
        message: `Another undo of run ${RUN} is at work, so this undo changed nothing. Wait until the other undo is done, then run this undo again. If you are sure that no other undo runs, delete the file runs/x.1.lock first.`,
      })
    );
    expect(applied).toEqual([]);
  });

  it('does not start when the lock cannot be made', async () => {
    expect(await undo(refusing({ type: 'io_failed', message: 'the disk is full' }), true)).toEqual(
      err({ code: 'journal_failed', message: 'The run journal could not be locked, so this undo did not start: the disk is full' })
    );
  });

  it('is not needed for the preview', async () => {
    const report = await undo(refusing({ type: 'busy', file: 'x' }), false);
    expect(report.ok && report.value.changes[0]?.status).toBe('will-undo');
  });

  it('reads the journal again when it has the run, so it does not repeat the undo that came first', async () => {
    const journal = seeded();
    const applied: string[] = [];
    const waited: RunJournal = {
      ...journal,
      exclusively: async (_runId, task) => {
        journal.records.set(RUN, { ...(journal.records.get(RUN) as object), changes: [{ ...change, undoneAt: NOW.toISOString() }] });
        return ok(await task());
      },
    };
    const report = await undo(waited, true, applied);
    expect(report.ok ? undefined : report.error.code).toBe('run_already_undone');
    expect(applied).toEqual([]);
  });

  it('gives the report of the undo it made', async () => {
    const report = await undo({ ...seeded(), exclusively: async (_runId, task) => ok(await task()) }, true);
    expect(report.ok && report.value.changes[0]?.status).toBe('undone');
  });
});
