import { z } from 'zod';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { CommandOptionMeta } from '@ask-marcel/office-core/use-cases/commands/command-types.ts';
import { findPlainTextQuoteBoundary, findQuoteBoundary } from '@ask-marcel/office-core/use-cases/commands/quote-boundary.ts';

/**
 * Strips quoted reply chains / forwarded-message blocks from an Outlook or
 * Gmail HTML email body so long threads don't duplicate quoted content into the
 * model's context. Conservative: truncates the body at the EARLIEST well-known
 * reply/forward boundary marker (quote-boundary.ts lists them) and replaces the
 * tail with a single visible placeholder — nothing is removed silently, and
 * `--keep-quoted true` on `convert-mail-to-markdown` restores the full body.
 * Pure string transform.
 */

const MARKER_TEXT = 'Quoted reply chain removed — pass --keep-quoted true to include it';

const STRIP_MARKER = `<p><em>[${MARKER_TEXT}]</em></p>`;

const PLAINTEXT_MARKER = `[${MARKER_TEXT}]`;

// What `--mark-quoted true` writes, alone on its line, where the quoted part
// starts. A caller splits the full body at it, so it is a contract: never
// reword it. An HTML comment, so a Markdown viewer does not show it, and
// turndown drops the comments of a mail body, so a mail cannot carry it unless
// a person types it.
const QUOTED_PART_LINE = '<!-- ask-marcel:quoted-part -->';

const stripQuotedReplies = (html: string): { readonly html: string; readonly stripped: boolean } => {
  const cut = findQuoteBoundary(html);
  if (cut === -1) return { html, stripped: false };
  return { html: `${html.slice(0, cut)}${STRIP_MARKER}`, stripped: true };
};

const stripQuotedPlainText = (text: string): { readonly text: string; readonly stripped: boolean } => {
  const cut = findPlainTextQuoteBoundary(text);
  if (cut === -1) return { text, stripped: false };
  return { text: `${text.slice(0, cut)}${PLAINTEXT_MARKER}`, stripped: true };
};

// The full plain-text body with the line where the quoted part starts. Every
// plain-text boundary is line-anchored, so the line is alone on its line.
const markQuotedPlainText = (text: string): string => {
  const cut = findPlainTextQuoteBoundary(text);
  return cut === -1 ? text : `${text.slice(0, cut)}${QUOTED_PART_LINE}\n${text.slice(cut)}`;
};

// The lines of a converted cut form before the line that holds its strip
// marker. The marker is the last element of the cut HTML, so its last
// occurrence is the real one even when the own text quotes the phrase.
const linesBeforeStripMarker = (markdown: string): string => markdown.slice(0, markdown.lastIndexOf('\n', markdown.lastIndexOf(MARKER_TEXT)) + 1);

/**
 * The full HTML body as Markdown, with the line where the quoted part starts.
 * The own text is taken from the default cut form, not converted alone: a cut
 * inside an open block (a blockquote, a list item) puts the strip marker inside
 * that block, and the caller needs the text before the line to be the same
 * bytes as the text before that marker line. The quoted part is converted on
 * its own: the parser drops the end tags of the blocks it opened in the own
 * text, so it reads as top-level Markdown and loses no text.
 */
const markQuotedHtml = (html: string, toMarkdown: (html: string) => Result<string, GraphError>): Result<string, GraphError> => {
  const cut = findQuoteBoundary(html);
  if (cut === -1) return toMarkdown(html);
  const own = toMarkdown(`${html.slice(0, cut)}${STRIP_MARKER}`);
  if (!own.ok) return own;
  const quoted = toMarkdown(html.slice(cut));
  if (!quoted.ok) return quoted;
  const quotedPart = quoted.value === '' ? '' : `\n\n${quoted.value}`;
  return ok(`${linesBeforeStripMarker(own.value)}${QUOTED_PART_LINE}${quotedPart}`);
};

// What the mail and group post commands do with the quoted part: cut it (the
// default), keep it, or keep it with the line. The line marks a part of the
// full body, so `--mark-quoted true` alone is refused, not ignored.
type QuotedMode = 'strip' | 'keep' | 'mark';

const quotedModeOf = (keepQuoted: string | undefined, markQuoted: string | undefined): Result<QuotedMode, GraphError> => {
  if (markQuoted === 'true' && keepQuoted !== 'true') {
    return err({
      type: 'validation_error',
      message: '--mark-quoted true needs --keep-quoted true: the line marks where the quoted part starts in the full body.',
    });
  }
  if (markQuoted === 'true') return ok('mark');
  return ok(keepQuoted === 'true' ? 'keep' : 'strip');
};

// Shared `--keep-quoted` schema field + option meta for every command that can
// hand an Outlook `.msg` to the markdown dispatch (the six converters below and
// `convert-mail-to-markdown`'s own Graph-body path). Declared once so the six
// descriptions cannot drift apart, and so the strip marker's remedy is real on
// every command that can emit it.
const keepQuotedSchemaField = z.enum(['true', 'false']).optional();

const keepQuotedOption: CommandOptionMeta = {
  name: 'keep-quoted',
  key: 'keepQuoted',
  required: false,
  description:
    'Applies to email input only: an Outlook `.msg` or a raw `.eml`. The quoted reply chain / forwarded-message block is stripped by default (it duplicates history and inflates the context budget) and replaced with a single visible marker naming this flag, so nothing is removed silently. Pass `--keep-quoted true` to render the full body. The recognized markers are the same set `convert-mail-to-markdown` uses — see `{bin} docs convert-mail-to-markdown`.',
  argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
};

// Shared `--mark-quoted` schema field + option meta for the two commands that
// render a whole message: `convert-mail-to-markdown` and
// `convert-group-post-to-markdown`.
const markQuotedSchemaField = z.enum(['true', 'false']).optional();

const markQuotedOption: CommandOptionMeta = {
  name: 'mark-quoted',
  key: 'markQuoted',
  required: false,
  description: `Only together with \`--keep-quoted true\`. Pass \`--mark-quoted true\` to write one fixed line, alone on its line, where the quoted reply chain or forwarded-message block starts: \`${QUOTED_PART_LINE}\`. The text before the line is the same bytes as the text before the strip marker line of the default form, so a caller can split the full body into the own text and the quoted part. The cut uses the same markers as the default strip. A body with no quoted part has no line. The line is an HTML comment, so a Markdown viewer does not show it. \`--mark-quoted true\` without \`--keep-quoted true\` is refused with a validation error.`,
  argumentHint: { kind: 'magicValue', values: ['true', 'false'] },
};

export {
  keepQuotedOption,
  keepQuotedSchemaField,
  markQuotedHtml,
  markQuotedOption,
  markQuotedPlainText,
  markQuotedSchemaField,
  quotedModeOf,
  stripQuotedPlainText,
  stripQuotedReplies,
};
export type { QuotedMode };
