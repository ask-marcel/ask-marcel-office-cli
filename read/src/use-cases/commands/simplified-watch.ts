import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { simplifiedField } from '../../domain/simplified-text.ts';
import type { Converters } from '../ports/converters.ts';
import type { MsgAttachmentConverter } from './msg-to-markdown.ts';

type Field = { readonly simplified?: true };

type SimplifiedWatch = {
  readonly converters: Converters;
  readonly recurse: (convert: MsgAttachmentConverter) => MsgAttachmentConverter;
  /** The field for the answer, once all its parts are converted. */
  readonly field: () => Field;
};

/**
 * The converters for one answer that is made of several texts (a header, a body,
 * a quoted part, attachments), and the word if one of these texts was simplified.
 * Each text is asked when it comes from the converter: a mail can write the words
 * of the note itself, in a code block or in a plain text.
 */
const watchSimplified = (converters: Converters): SimplifiedWatch => {
  let field: Field = {};
  const htmlToMarkdown = (html: string): Result<string, GraphError> => {
    const converted = converters.htmlToMarkdown(html);
    if (converted.ok) field = { ...field, ...simplifiedField(converted.value) };
    return converted;
  };
  return {
    converters: { ...converters, htmlToMarkdown },
    recurse: (convert) => async (bytes, name) => {
      const attached = await convert(bytes, name);
      if (attached.ok && (attached.value as Field).simplified) field = { simplified: true };
      return attached;
    },
    field: () => field,
  };
};

export { watchSimplified };
