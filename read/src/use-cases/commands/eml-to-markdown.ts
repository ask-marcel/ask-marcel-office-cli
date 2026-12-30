import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { watchSimplified } from './simplified-watch.ts';
import { renderMsg } from './msg-to-markdown.ts';
import type { MsgAttachmentConverter, MsgToMarkdownOptions } from './msg-to-markdown.ts';
import type { Converters } from '../ports/converters.ts';

/**
 * Render a raw RFC 822 message (`.eml`) exactly as an Outlook `.msg` renders: the
 * parser maps it onto the same shape, so the subject, the header block, the
 * quote stripping (`keepQuoted`), the `cid:` placeholders and the recursive
 * attachments are the `.msg` renderer's own. `recurse` and `depth` work as in
 * `msgToMarkdown`.
 */
const emlToMarkdown = async (converters: Converters, bytes: Uint8Array, opts: MsgToMarkdownOptions, recurse: MsgAttachmentConverter): Promise<Result<unknown, GraphError>> => {
  const parsed = await converters.extractEml(bytes);
  if (!parsed.ok) return parsed;
  const watch = watchSimplified(converters);
  const text = await renderMsg(watch.converters, parsed.value, opts, watch.recurse(recurse));
  return ok({ contentType: 'text/markdown', size: new TextEncoder().encode(text).byteLength, text, ...watch.field() });
};

export { emlToMarkdown };
