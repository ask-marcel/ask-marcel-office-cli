import { err } from '@ask-marcel/office-core/domain/result.ts';
import { missingField } from './missing-part.ts';
import type { MissingPart } from './missing-part.ts';
import type { ReadCommand, CommandOptionMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';

/**
 * Graph caps a page of channel messages (and of a message's replies) at 50:
 * `$top=51` is a 400 naming the limit (probed live 2026-09-09). The generic
 * `--top` flag promises up to 1,000, so these commands carry their own flag
 * wording and refuse a larger page before the round trip.
 */
const CHANNEL_MESSAGES_TOP_CAP = 50;

const CHANNEL_MESSAGES_TOP_OPTION: CommandOptionMeta = {
  name: 'top',
  key: 'top',
  required: false,
  description:
    'OData $top: page size, 1 to 50 (Graph caps a page of channel messages at 50 and answers 400 above it; the CLI refuses larger values up front). Without it Graph picks its own page size, around 20. Older messages continue through the `next:` footer with `next-page`.',
};

/** Wraps an execute so a `--top` above the cap is refused before Graph is called. */
const createTopCappedExecute =
  (inner: ReadCommand['execute']): ReadCommand['execute'] =>
  async (graph, params) => {
    if (Number(params['top']) > CHANNEL_MESSAGES_TOP_CAP) {
      return err({
        type: 'validation_error',
        message: `--top must be at most ${CHANNEL_MESSAGES_TOP_CAP}: Graph caps a page of channel messages at ${CHANNEL_MESSAGES_TOP_CAP} and answers 400 above it. Continue through the \`next:\` footer with \`next-page\`.`,
      });
    }
    return inner(graph, params);
  };

export { CHANNEL_MESSAGES_TOP_CAP, CHANNEL_MESSAGES_TOP_OPTION, createTopCappedExecute };

/** A Graph `@odata.nextLink` as the relative path the client takes; `undefined` when there is no next page. */
const relativeGraphPath = (link: string | undefined): string | undefined => (link === undefined ? undefined : link.replace(/^https:\/\/graph\.microsoft\.com\/v1\.0/, ''));

type MarkdownEnvelope = {
  readonly contentType: 'text/markdown';
  readonly size: number;
  readonly text: string;
  readonly note?: string;
  readonly missing?: ReadonlyArray<MissingPart>;
};

/** The `{ contentType, size, text, note?, missing? }` envelope every markdown command answers with; `size` is the UTF-8 byte count. */
const markdownEnvelope = (text: string, notes: ReadonlyArray<string>, missing: ReadonlyArray<MissingPart> = []): MarkdownEnvelope => ({
  contentType: 'text/markdown',
  size: new TextEncoder().encode(text).byteLength,
  text,
  ...(notes.length > 0 ? { note: notes.join('; ') } : {}),
  ...missingField(missing),
});

export { markdownEnvelope, relativeGraphPath };
export type { MarkdownEnvelope };
