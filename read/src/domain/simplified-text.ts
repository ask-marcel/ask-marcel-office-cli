/**
 * The note above a text that is not the full markdown of its HTML, and the field
 * that says so in an answer. A program reads the field, a person reads the note.
 */

const TOO_MUCH_WORK_NOTE = '> _this HTML is too large or too deeply nested for markdown; showing its plain text, without its links and pictures_';

const failedConversionNote = (message: string): string => `> _markdown conversion failed: ${message}; showing stripped HTML body_`;

// Turndown escapes a `>` that a mail writes at the start of a line, so no text of a mail looks like a note.
const NOTE_LINE = /^> _(?:this HTML is too large or too deeply nested for markdown|markdown conversion failed:)/m;

const simplifiedField = (markdown: string): { readonly simplified?: true } => (NOTE_LINE.test(markdown) ? { simplified: true } : {});

export { failedConversionNote, simplifiedField, TOO_MUCH_WORK_NOTE };
