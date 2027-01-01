import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';

/*
 * The json content of a transcript as markdown: a paragraph for each speaker in
 * turn, `**<speaker>** (00:03:12): <text>`, and a new one when the speaker talks
 * on for a minute. The names and the words
 * come from the meeting, so a name cannot break the bold marker, and no text
 * can start a paragraph of its own and pass for another speaker, be a link, an
 * image or HTML, or send a control sequence to a terminal.
 */

type Entry = { readonly speaker: string; readonly seconds: number | undefined; readonly text: string };
type TranscriptMarkdown = { readonly text: string; readonly notes: ReadonlyArray<string> };

const UNKNOWN_SPEAKER = 'Unknown speaker';
const UNKNOWN_TIME = '--:--:--';

// Assumption: we did not see which form SharePoint sends, so both are read, the
// .NET one (`1.02:03:04.5`, with the days before a dot) and the ISO one (probe
// P8 of the design). The groups are the days, the hours, the minutes, the seconds.
const CLOCK_OFFSET = /^(?:(\d+)\.)?(\d+):(\d{2}):(\d{2}(?:\.\d+)?)$/;
const ISO_OFFSET = /^P(?:(\d+)D)?(?:T(.+))?$/;
const ISO_TIME = /^(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?$/;

const isoParts = (offset: string): ReadonlyArray<string | undefined> | undefined => {
  const [, days, time] = ISO_OFFSET.exec(offset) ?? [];
  if (days === undefined && time === undefined) return undefined;
  const parts = ISO_TIME.exec(time ?? '');
  return parts === null ? undefined : [days, ...parts.slice(1)];
};

const secondsOf = (offset: unknown): number | undefined => {
  if (typeof offset !== 'string') return undefined;
  const parts: ReadonlyArray<string | undefined> | undefined = CLOCK_OFFSET.exec(offset)?.slice(1) ?? isoParts(offset);
  if (parts === undefined) return undefined;
  const [days = 0, hours = 0, minutes = 0, seconds = 0] = parts.map((part) => Number(part ?? 0));
  return (days * 24 + hours) * 3600 + minutes * 60 + seconds;
};

const twoDigits = (value: number): string => String(value).padStart(2, '0');

// The fraction of a second orders the entries, and is cut here, not rounded.
const timeOf = (seconds: number | undefined): string =>
  seconds === undefined ? UNKNOWN_TIME : [seconds / 3600, (seconds / 60) % 60, seconds % 60].map((part) => twoDigits(Math.floor(part))).join(':');

const oneLine = (value: unknown): string => (typeof value === 'string' ? value.replaceAll(/[\s\p{Cc}]+/gu, ' ').trim() : '');

const escapedName = (name: string): string => name.replaceAll(/[\\*_`~&[\]<>]/g, String.raw`\$&`);

// The invisible characters that turn the direction of a text: with one of them, a
// name can show the letters of another name.
const DIRECTION_MARKS = /[\u202A-\u202E\u2066-\u2069]/g;

const speakerOf = (value: unknown): string => escapedName(oneLine(typeof value === 'string' ? value.replaceAll(DIRECTION_MARKS, '') : '')) || UNKNOWN_SPEAKER;

// Only what opens a link, an image or HTML, so that the words stay easy to read.
const escapedWords = (words: string): string => words.replaceAll(/[\\[<]/g, String.raw`\$&`);

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null;

const entryOf = (raw: unknown): ReadonlyArray<Entry> => {
  if (!isRecord(raw)) return [];
  const text = oneLine(raw['text']);
  return text === '' ? [] : [{ speaker: speakerOf(raw['speakerDisplayName']), seconds: secondsOf(raw['startOffset']), text: escapedWords(text) }];
};

// In the order they were said. When one time is not readable, the order of the answer stands.
const inOrder = (entries: ReadonlyArray<Entry>): ReadonlyArray<Entry> =>
  entries.some((entry) => entry.seconds === undefined) ? entries : entries.toSorted((a, b) => Number(a.seconds) - Number(b.seconds));

// One microphone in a room gives one name for a whole meeting. Without this rule, all
// of it was one line with one time (a real meeting, 2027-01-01). One rule is enough:
// a pause of a minute starts a new paragraph too, and an entry is never cut.
const PARAGRAPH_SECONDS = 60;

const goesOn = (opened: Entry | undefined, next: Entry): boolean => {
  if (opened?.speaker !== next.speaker) return false;
  // A time that can be read is worth a paragraph after one that cannot.
  return next.seconds === undefined || (opened.seconds !== undefined && next.seconds - opened.seconds < PARAGRAPH_SECONDS);
};

// Each entry gives the text it adds, so a meeting of many hours takes linear time.
const paragraphs = (entries: ReadonlyArray<Entry>): string => {
  const added: string[] = [];
  let opened: Entry | undefined;
  for (const entry of entries) {
    const isSame = goesOn(opened, entry);
    const before = opened === undefined ? '' : '\n\n';
    added.push(isSame ? ` ${entry.text}` : `${before}**${entry.speaker}** (${timeOf(entry.seconds)}): ${entry.text}`);
    if (!isSame) opened = entry;
  }
  return added.join('');
};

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
  return ok({ text: entries.length === 0 ? '' : `${paragraphs(entries)}\n`, notes });
};

export { transcriptMarkdown };
