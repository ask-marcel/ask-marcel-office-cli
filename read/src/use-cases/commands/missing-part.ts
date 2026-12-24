import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';

/**
 * A part that an answer does not hold although the call succeeded: Graph refused it, or a limit cut it.
 * A field and not only a sentence in the note, so that a program does not take the answer for whole.
 * A `value` is a field of the answer that stays empty, `name` is its name; a `file-count` is the number for one row, `name` is its address.
 * A `drive` is a library or a place with libraries, `name` is its name or its address.
 * `not-found` says that nothing answers to the reference, `not-converted` and `unreadable` that a file came and could not be used.
 * `name` says which one when there can be more than one, `count` how many are missing when that is known,
 * and `read` how many of the same kind did come.
 */
type MissingPart = {
  readonly part: 'replies' | 'posts' | 'picture' | 'link' | 'attachments' | 'owners' | 'members' | 'grants' | 'file' | 'value' | 'file-count' | 'drive';
  readonly reason: 'refused' | 'limit' | 'too-large' | 'not-a-picture' | 'not-found' | 'not-converted' | 'unreadable';
  readonly name?: string;
  readonly count?: number;
  readonly read?: number;
  readonly error?: GraphError;
};

/** The field to add to an answer: absent when the answer is whole. */
const missingField = (missing: ReadonlyArray<MissingPart>): { readonly missing?: ReadonlyArray<MissingPart> } => (missing.length === 0 ? {} : { missing });

/** A field of the answer that stays empty because Graph refused the read behind it. */
const missingValue = (name: string, error: GraphError): MissingPart => ({ part: 'value', reason: 'refused', name, error });

export { missingField, missingValue };
export type { MissingPart };
