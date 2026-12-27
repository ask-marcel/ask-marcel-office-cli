import { z } from 'zod';
import type { GraphError } from '../../domain/graph-error.ts';
import type { Result } from '../../domain/result.ts';
import { err } from '../../domain/result.ts';
import type { RunJournal, RunLockError } from '../ports/run-journal.ts';
import type { UndoProgress } from './undo-run.ts';

/*
 * How far a command is with a change of more than one write (the move of a To
 * Do task). The run journal gets its record only at the end, so a command that
 * was killed left nothing there. The note is the same progress that an undo
 * keeps in the record of its run.
 */

/** `end` removes the note. */
export type WorkProgress = UndoProgress & { readonly end: () => Promise<unknown> };

/** Runs `task` with the progress of the change `key`, one process at a time. */
export type WorkNotes = <T>(key: string, task: (progress: WorkProgress) => Promise<Result<T, GraphError>>) => Promise<Result<T, GraphError>>;

const keptSchema = z.object({ at: z.string(), data: z.record(z.string(), z.unknown()) });

const refused = (code: string, message: string): Result<never, GraphError> => err({ type: 'validation_error', code, message });

const notAlone = (error: RunLockError): Result<never, GraphError> =>
  error.type === 'busy'
    ? refused(
        'work_running',
        `Another run of this command is at work on the same item, so this run changed nothing. Wait until the other run is done, then run this command again. If you are sure that no other run is at work, delete the file ${error.file} first.`
      )
    : refused('journal_failed', `The run journal could not be used, so this command did not start: ${error.message}`);

/** The notes of a journal, if it keeps any. */
export const notesOf = (journal: RunJournal, now: () => Date): WorkNotes | undefined => {
  const { work } = journal;
  if (work === undefined) return undefined;
  return async (key, task) => {
    const done = await work(key, async (note) => {
      const kept = note.kept === undefined ? undefined : keptSchema.safeParse(note.kept);
      if (kept?.success === false) return refused('work_unreadable', `The note of an earlier run of this command is not readable, so this run changed nothing: ${note.file}`);
      return task({
        complete: true,
        ...(kept === undefined ? {} : { kept: kept.data }),
        keep: async (data) => note.keep({ at: now().toISOString(), data }),
        now,
        end: note.end,
      });
    });
    return done.ok ? done.value : notAlone(done.error);
  };
};
