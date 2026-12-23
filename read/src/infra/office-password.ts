import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from './graph-client.ts';

/**
 * Tells whether a password closes an Office file, so that no reader takes the file for a damaged one.
 *
 * Office puts a locked .docx, .pptx or .xlsx in an OLE container, with the package in `EncryptedPackage`
 * and the way to open it in `EncryptionInfo`. The zip readers only say that it is no zip. A file closed
 * by a rights policy has the first stream and not the second: no password opens it, so it does not count.
 * A locked .doc keeps its `WordDocument` stream and sets a bit in the head of it; its text then reads as
 * noise and not as an error.
 */
// The high byte of the flags in the head of the `WordDocument` stream, and its bit for a locked file.
const DOC_FLAGS = 0x0b;
const DOC_LOCKED = 0x01;

const isClosedByPassword = async (bytes: Uint8Array): Promise<boolean> => {
  try {
    const { CFB } = await import('xlsx');
    const box = CFB.read(bytes, { type: 'array' });
    if (CFB.find(box, '/EncryptedPackage') !== null && CFB.find(box, '/EncryptionInfo') !== null) return true;
    const head = CFB.find(box, '/WordDocument')?.content;
    return head !== undefined && (Number(head[DOC_FLAGS]) & DOC_LOCKED) !== 0;
  } catch {
    // No container, or a damaged one: the reader of the file says what is wrong with it.
    return false;
  }
};

const passwordError = (kind: string): Result<never, GraphError> =>
  err({
    type: 'api_error',
    status: 415,
    message: `${kind} is password-protected — it cannot be read without the password. Ask the sender for a copy without a password, or open it with the password and save it without one.`,
  });

/** The error of a read that failed: the password when one closes the file, else the words of the reader. */
const officeReadError = async (bytes: Uint8Array, kind: string, failed: string, error: unknown): Promise<Result<never, GraphError>> =>
  (await isClosedByPassword(bytes))
    ? passwordError(kind)
    : err({ type: 'api_error', status: 500, message: `${failed}: ${error instanceof Error ? error.message : String(error)}` });

export { isClosedByPassword, officeReadError, passwordError };
