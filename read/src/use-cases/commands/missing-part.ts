import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';

/**
 * A part that an answer does not hold although the call succeeded: Graph refused it, or a limit cut it.
 * A field and not only a sentence in the note, so that a program does not take the answer for whole.
 * `name` says which one when there can be more than one, `count` how many are missing when that is known,
 * and `read` how many of the same kind did come.
 */
type MissingPart = {
  readonly part: 'replies' | 'picture' | 'link' | 'attachments';
  readonly reason: 'refused' | 'limit' | 'too-large' | 'not-a-picture';
  readonly name?: string;
  readonly count?: number;
  readonly read?: number;
  readonly error?: GraphError;
};

/** The field to add to an answer: absent when the answer is whole. */
const missingField = (missing: ReadonlyArray<MissingPart>): { readonly missing?: ReadonlyArray<MissingPart> } => (missing.length === 0 ? {} : { missing });

export { missingField };
export type { MissingPart };
