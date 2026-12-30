/**
 * The note above a text that is not the full markdown of its HTML, and the field
 * that says so in an answer. A program reads the field, a person reads the note.
 */

const TOO_MUCH_WORK_NOTE = '> _this HTML is too large or too deeply nested for markdown; showing its plain text, without its links and pictures_';

const FAILED = '> _markdown conversion failed: ';

const failedConversionNote = (message: string): string => `${FAILED}${message}; showing stripped HTML body_`;

/** `markdown` is the text of one conversion, not a whole answer: the converter writes its note at the very start. */
const simplifiedField = (markdown: string): { readonly simplified?: true } => (markdown.startsWith(TOO_MUCH_WORK_NOTE) || markdown.startsWith(FAILED) ? { simplified: true } : {});

export { failedConversionNote, simplifiedField, TOO_MUCH_WORK_NOTE };
