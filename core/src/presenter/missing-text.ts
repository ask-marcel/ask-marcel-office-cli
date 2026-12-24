import { withoutLineBreaks } from './one-line.ts';

/**
 * The `missing` field of an answer (each part that the answer does not hold) for text output. A text answer
 * prints its text alone, and a list with a nested field loses its compact form, so the parts get lines of their own.
 */

const isRecord = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value);

type MissingEntry = Record<string, unknown> & { readonly part: string; readonly reason: string };

const isMissingEntry = (value: unknown): value is MissingEntry => isRecord(value) && typeof value.part === 'string' && typeof value.reason === 'string';

// The name and the error text come from outside: a mail names its own pictures.
const onOneLine = (value: string): string => withoutLineBreaks(value).replaceAll(/\s+/g, ' ');

const messageOf = (error: unknown): string => (isRecord(error) && typeof error.message === 'string' ? `: ${onOneLine(error.message)}` : '');

const missingLine = ({ part, reason, name, count, read, error }: MissingEntry): string => {
  const what = typeof name === 'string' ? `${part} ${onOneLine(name)}` : part;
  const leftOut = typeof count === 'number' ? `, ${count} left out` : '';
  const came = typeof read === 'number' ? `, ${read} read` : '';
  return `missing: ${what} (${reason}${leftOut}${came}${messageOf(error)})\n`;
};

/** The answer without its missing parts, and the lines that name them; the answer as it is when it names none in this form. */
const splitMissing = (data: Record<string, unknown>): { readonly rest: Record<string, unknown>; readonly lines: string } => {
  const { missing, ...rest } = data;
  if (!Array.isArray(missing) || missing.length === 0 || !missing.every(isMissingEntry)) return { rest: data, lines: '' };
  return { rest, lines: `\n${missing.map(missingLine).join('')}` };
};

export { splitMissing };
