import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The json content of a transcript as markdown: one paragraph each time the
 * speaker changes, `**<speaker>** (00:03:12): <text>`. The names and the words
 * come from the meeting, so a name cannot break the bold marker, and no text
 * can start a paragraph of its own and pass for another speaker.
 */

type Entry = { readonly speaker: string; readonly seconds: number | undefined; readonly text: string };
type TranscriptMarkdown = { readonly text: string; readonly notes: ReadonlyArray<string> };

const UNKNOWN_SPEAKER = 'Unknown speaker';
const UNKNOWN_TIME = '--:--:--';

// Assumption: we did not see which form SharePoint sends, so both are read
// (probe P8 of the design). A fraction of a second is cut, not rounded.
const CLOCK_OFFSET = /^(\d+):(\d{2}):(\d{2})(?:\.\d+)?$/;
const ISO_OFFSET = /^PT(?=\d)(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)(?:\.\d+)?S)?$/;

const secondsOf = (offset: unknown): number | undefined => {
  if (typeof offset !== 'string') return undefined;
  const parts = CLOCK_OFFSET.exec(offset) ?? ISO_OFFSET.exec(offset);
  return parts === null ? undefined : Number(parts[1] ?? 0) * 3600 + Number(parts[2] ?? 0) * 60 + Number(parts[3] ?? 0);
};

const twoDigits = (value: number): string => String(value).padStart(2, '0');

const timeOf = (seconds: number | undefined): string =>
  seconds === undefined ? UNKNOWN_TIME : [Math.floor(seconds / 3600), Math.floor(seconds / 60) % 60, seconds % 60].map(twoDigits).join(':');

const oneLine = (value: unknown): string => (typeof value === 'string' ? value.replaceAll(/\s+/g, ' ').trim() : '');

const escaped = (name: string): string => name.replaceAll(/[\\*_`[\]<>]/g, String.raw`\$&`);

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null;

const entryOf = (raw: unknown): ReadonlyArray<Entry> => {
  if (!isRecord(raw)) return [];
  const text = oneLine(raw['text']);
  return text === '' ? [] : [{ speaker: escaped(oneLine(raw['speakerDisplayName'])) || UNKNOWN_SPEAKER, seconds: secondsOf(raw['startOffset']), text }];
};

// In the order they were said. When one time is not readable, the order of the answer stands.
const inOrder = (entries: ReadonlyArray<Entry>): ReadonlyArray<Entry> =>
  entries.some((entry) => entry.seconds === undefined) ? entries : entries.toSorted((a, b) => Number(a.seconds) - Number(b.seconds));

const paragraphs = (entries: ReadonlyArray<Entry>): ReadonlyArray<string> =>
  entries.reduce<ReadonlyArray<string>>((written, entry, at) => {
    if (entries[at - 1]?.speaker === entry.speaker) return [...written.slice(0, -1), `${written.at(-1)} ${entry.text}`];
    return [...written, `**${entry.speaker}** (${timeOf(entry.seconds)}): ${entry.text}`];
  }, []);

const transcriptMarkdown = (content: unknown): Result<TranscriptMarkdown, GraphError> => {
  const raw = isRecord(content) ? content['entries'] : undefined;
  if (!Array.isArray(raw)) {
    return err({ type: 'api_error', status: 502, code: 'transcript_unreadable', message: 'SharePoint did not answer with the entries of a transcript. Try `--format vtt`.' });
  }
  const entries = inOrder(raw.flatMap(entryOf));
  const notes = [
    ...(entries.length === 0 ? ['the transcript has no words'] : []),
    ...(entries.some((entry) => entry.seconds === undefined) ? ['some times could not be read, so the paragraphs are in the order that SharePoint gives'] : []),
  ];
  return ok({ text: entries.length === 0 ? '' : `${paragraphs(entries).join('\n\n')}\n`, notes });
};

export { transcriptMarkdown };
