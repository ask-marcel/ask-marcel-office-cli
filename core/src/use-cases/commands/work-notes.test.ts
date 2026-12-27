import { describe, expect, it } from 'bun:test';
import type { GraphError } from '../../domain/graph-error.ts';
import type { Result } from '../../domain/result.ts';
import { err, ok } from '../../domain/result.ts';
import { createRunJournalFake } from '../../test-helpers/run-journal-fake.ts';
import type { RunJournal, RunLockError, WorkNote } from '../ports/run-journal.ts';
import type { WorkNotes, WorkProgress } from './work-notes.ts';
import { notesOf } from './work-notes.ts';

/* The progress of a command, as the note in the run journal gives it. */

const NOW = new Date('2026-11-18T09:05:07.000Z');

const journalWith = (note: Partial<WorkNote>): RunJournal => ({
  ...createRunJournalFake(),
  work: async (_key, task) => ok(await task({ file: 'runs/work-1.json', keep: async () => ok(undefined), end: async () => undefined, ...note })),
});

const notes = (journal: RunJournal): WorkNotes => {
  const found = notesOf(journal, () => NOW);
  if (found === undefined) throw new Error('no notes');
  return found;
};

const refusing = (error: RunLockError): RunJournal => ({ ...createRunJournalFake(), work: async () => err(error) });

const seen = async (progress: WorkProgress): Promise<Result<unknown, GraphError>> => ok([progress.complete, 'kept' in progress, progress.kept, progress.now()]);

describe('the notes of a command', () => {
  it('are not there for a journal that keeps none', () => {
    expect(notesOf(createRunJournalFake(), () => NOW)).toBeUndefined();
  });

  it('give what an earlier run kept, and keep the progress with its time', async () => {
    const kept = { at: '2026-11-18T09:00:00.000Z', data: { copyId: 'x' } };
    expect(await notes(journalWith({}))('a', seen)).toEqual(ok([true, false, undefined, NOW]));
    expect(await notes(journalWith({ kept }))('a', seen)).toEqual(ok([true, true, kept, NOW]));
    const written: unknown[] = [];
    const keep: WorkNote['keep'] = async (data) => {
      written.push(data);
      return ok(undefined);
    };
    await notes(journalWith({ keep }))('a', async (progress) => {
      await progress.keep({ copyId: 'y' });
      return ok(undefined);
    });
    expect(written).toEqual([{ at: NOW.toISOString(), data: { copyId: 'y' } }]);
  });

  it('refuse the run when the note is not readable, when another run has it, and when the disk fails', async () => {
    const task = async (): Promise<never> => expect.unreachable('the task');
    expect(await notes(journalWith({ kept: null }))('a', task)).toEqual(
      err({
        type: 'validation_error',
        code: 'work_unreadable',
        message: 'The note of an earlier run of this command is not readable, so this run changed nothing: runs/work-1.json',
      })
    );
    expect(await notes(refusing({ type: 'busy', file: 'runs/work-1.1.lock' }))('a', task)).toEqual(
      err({
        type: 'validation_error',
        code: 'work_running',
        message:
          'Another run of this command is at work on the same item, so this run changed nothing. Wait until the other run is done, then run this command again. If you are sure that no other run is at work, delete the file runs/work-1.1.lock first.',
      })
    );
    expect(await notes(refusing({ type: 'io_failed', message: 'the disk is full' }))('a', task)).toEqual(
      err({ type: 'validation_error', code: 'journal_failed', message: 'The run journal could not be used, so this command did not start: the disk is full' })
    );
  });
});
