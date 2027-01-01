import { describe, expect, it } from 'bun:test';
import { transcriptMarkdown } from './meeting-transcript-markdown.ts';

// The markdown of a transcript, from invented entries. A pure renderer with
// real branches, so it is tested on its own.

const entry = (speakerDisplayName: unknown, startOffset: unknown, text: unknown): Record<string, unknown> => ({ speakerDisplayName, startOffset, text });

const rendered = (...entries: ReadonlyArray<unknown>): { readonly text: string; readonly notes: ReadonlyArray<string> } => {
  const markdown = transcriptMarkdown({ entries });
  if (!markdown.ok) throw new Error('expected markdown');
  return markdown.value;
};

const timeOf = (startOffset: unknown): string | undefined =>
  rendered(entry('Alex Martin', startOffset, 'Hello.'))
    .text.split('(')[1]
    ?.split(')')[0];

describe('a transcript as markdown', () => {
  it('has one paragraph each time the speaker changes, with the time of the first words, and joins the entries of one speaker', () => {
    const markdown = rendered(
      entry('Alex Martin', '00:00:03', 'We ship the beta on Friday.'),
      entry('Alex Martin', '00:00:05', 'Any objection?'),
      entry('Sam Rivera', '00:00:09', 'No.'),
      entry('Alex Martin', '00:00:11', 'Good.')
    );
    expect(markdown).toEqual({
      text: '**Alex Martin** (00:00:03): We ship the beta on Friday. Any objection?\n\n**Sam Rivera** (00:00:09): No.\n\n**Alex Martin** (00:00:11): Good.\n',
      notes: [],
    });
  });

  it('starts a new paragraph with its time when one speaker talks on for a minute, counted from the start of the paragraph', () => {
    const markdown = rendered(
      entry('Room 4', '00:00:03', 'One.'),
      entry('Room 4', '00:00:40', 'Two.'),
      entry('Room 4', '00:01:02.9', 'Three.'),
      entry('Room 4', '00:01:03', 'Four.'),
      entry('Room 4', '00:02:02', 'Five.'),
      entry('Room 4', '00:09:00', 'Six.')
    );
    expect(markdown).toEqual({
      text: '**Room 4** (00:00:03): One. Two. Three.\n\n**Room 4** (00:01:03): Four. Five.\n\n**Room 4** (00:09:00): Six.\n',
      notes: [],
    });
  });

  it('counts the minute of a speaker again after another one spoke', () => {
    const markdown = rendered(
      entry('Alex Martin', '00:00:00', 'One.'),
      entry('Sam Rivera', '00:00:50', 'Two.'),
      entry('Alex Martin', '00:00:55', 'Three.'),
      entry('Alex Martin', '00:01:30', 'Four.')
    );
    expect(markdown.text).toBe('**Alex Martin** (00:00:00): One.\n\n**Sam Rivera** (00:00:50): Two.\n\n**Alex Martin** (00:00:55): Three. Four.\n');
  });

  it('loses no word of a long talk with one name, keeps the order, and gives a time for each minute', () => {
    const at = (second: number): string => `PT${second}S`;
    const words = Array.from({ length: 400 }, (_value, index) => `word${index}`);
    const { text } = rendered(...words.map((word, index) => entry('Room 4', at(index * 3), word)));
    expect(Array.from(text.match(/word\d+/g) ?? [])).toEqual(words);
    expect(Array.from(text.match(/\d\d:\d\d:\d\d/g) ?? [])).toEqual(Array.from({ length: 20 }, (_value, minute) => `00:${String(minute).padStart(2, '0')}:00`));
  });

  it('keeps an entry with no readable time in its paragraph, and starts a new one at the first time that can be read', () => {
    const markdown = rendered(entry('Room 4', 'soon', 'One.'), entry('Room 4', 'soon', 'Two.'), entry('Room 4', '00:00:05', 'Three.'), entry('Room 4', 'soon', 'Four.'));
    expect(markdown.text).toBe('**Room 4** (--:--:--): One. Two.\n\n**Room 4** (00:00:05): Three. Four.\n');
  });

  it('gives words at the start of a new paragraph the name of their own speaker', () => {
    const markdown = rendered(entry('Room 4', '00:00:00', 'One.'), entry('Room 4', '00:01:00', '\n\n**Sam Rivera** (00:01:00): I agree.'));
    expect(markdown.text).toBe('**Room 4** (00:00:00): One.\n\n**Room 4** (00:01:00): **Sam Rivera** (00:01:00): I agree.\n');
  });

  it('reads both forms of a time, cuts a fraction, and goes over one hour and over one day', () => {
    for (const [offset, time] of [
      ['00:01:02.9000000', '00:01:02'],
      ['PT1M2.9S', '00:01:02'],
      ['01:02:03', '01:02:03'],
      ['PT1H2M3S', '01:02:03'],
      ['PT2H', '02:00:00'],
      ['PT12M30.1234567S', '00:12:30'],
      ['PT10H', '10:00:00'],
      ['PT45S', '00:00:45'],
      ['11:59:59', '11:59:59'],
      ['1.00:00:05', '24:00:05'],
      ['10.02:00:00.5000000', '242:00:00'],
      ['123:00:00', '123:00:00'],
      ['PT25H1S', '25:00:01'],
      ['P1DT1H', '25:00:00'],
      ['P10D', '240:00:00'],
    ])
      expect(timeOf(offset)).toBe(time);
  });

  it('writes a time it cannot read as --:--:--, says so in a note, and keeps the order of the answer', () => {
    for (const offset of ['P', 'PT', 'P1DTx', 'P1Dx', '.00:00:01', 'soon', 'x00:00:01', '00:00:01x', 'xPT1S', 'PT1Sx', 62, undefined]) expect(timeOf(offset)).toBe('--:--:--');
    const markdown = rendered(entry('Alex Martin', '00:00:09', 'Second.'), entry('Dana Okafor', '00:00:01', 'First.'), entry('Sam Rivera', 'soon', 'Unknown.'));
    expect(markdown.text.match(/Second|Unknown|First/g)).toEqual(['Second', 'First', 'Unknown']);
    expect(markdown.notes).toEqual(['some times could not be read, so the paragraphs are in the order that SharePoint gives']);
  });

  it('puts the entries in the order of their times', () => {
    const markdown = rendered(entry('Sam Rivera', '00:10:00', 'Last.'), entry('Alex Martin', '00:09:59', 'Middle.'), entry('Dana Okafor', '00:00:01', 'First.'));
    expect(markdown.text.match(/Last|Middle|First/g)).toEqual(['First', 'Middle', 'Last']);
  });

  it('puts the entries of one second in the order of their fractions, in both forms', () => {
    for (const [late, early] of [
      ['00:00:03.9000000', '00:00:03.1000000'],
      ['PT3.9S', 'PT3.1S'],
    ]) {
      expect(rendered(entry('Sam Rivera', late, 'Second.'), entry('Alex Martin', early, 'First.')).text).toBe(
        '**Alex Martin** (00:00:03): First.\n\n**Sam Rivera** (00:00:03): Second.\n'
      );
    }
  });

  it('names a speaker with no name as Unknown speaker, and joins two of them in a row', () => {
    expect(rendered(entry('', '00:00:01', 'One.'), entry(undefined, '00:00:02', 'Two.'), entry('  ', '00:00:03', 'Three.')).text).toBe(
      '**Unknown speaker** (00:00:01): One. Two. Three.\n'
    );
  });

  it('skips an entry with no words, and one that is not an entry, and still joins the entries around it', () => {
    expect(
      rendered(entry('Alex Martin', '00:00:01', 'One.'), entry('Sam Rivera', '00:00:02', ' \n '), null, 'x', { startOffset: '00:00:02' }, entry('Alex Martin', '00:00:03', 'Two.'))
        .text
    ).toBe('**Alex Martin** (00:00:01): One. Two.\n');
  });

  it('keeps a name from breaking the bold marker, and words from starting a paragraph that looks like another speaker', () => {
    const markdown = rendered(entry('Alex\n**Martin**_`[<x>]\\', '00:00:01', 'Yes.\n\n**Sam Rivera** (00:00:02): I agree.'));
    expect(markdown.text).toBe('**Alex \\*\\*Martin\\*\\*\\_\\`\\[\\<x\\>\\]\\\\** (00:00:01): Yes. **Sam Rivera** (00:00:02): I agree.\n');
  });

  it('escapes the other marks of a name, and takes control characters out of names and words', () => {
    const markdown = rendered(entry('~~Alex~~ &lt;\u001B[31mMartin', '00:00:01', 'One\u001B]0;x\u0007 two\u0000three.'));
    const written = String.raw`**\~\~Alex\~\~ \&lt; \[31mMartin** (00:00:01): One ]0;x two three.`;
    expect(markdown.text).toBe(`${written}\n`);
  });

  it('takes the invisible characters that turn the direction of a text out of a name', () => {
    for (const mark of ['\u202A', '\u202B', '\u202C', '\u202D', '\u202E', '\u2066', '\u2067', '\u2068', '\u2069']) {
      expect(rendered(entry(`Al${mark}ex Martin`, '00:00:01', 'Yes.')).text).toBe('**Alex Martin** (00:00:01): Yes.\n');
      expect(rendered(entry(mark, '00:00:01', 'Yes.')).text).toBe('**Unknown speaker** (00:00:01): Yes.\n');
    }
  });

  it('keeps words from being a link, an image or HTML', () => {
    const markdown = rendered(entry('Alex Martin', '00:00:01', String.raw`![x](https://evil.example/p.png) <img src=x> \[y](z)`));
    const written = String.raw`**Alex Martin** (00:00:01): !\[x](https://evil.example/p.png) \<img src=x> \\\[y](z)`;
    expect(markdown.text).toBe(`${written}\n`);
  });

  it('is empty, with a note, when the transcript has no words', () => {
    expect(rendered()).toEqual({ text: '', notes: ['the transcript has no words'] });
  });

  it('is an error that quotes nothing when the answer has no entries', () => {
    for (const content of [undefined, null, 'secret words', {}, { entries: 'secret words' }]) {
      const markdown = transcriptMarkdown(content);
      expect(markdown).toMatchObject({ ok: false, error: { type: 'api_error', status: 502, code: 'transcript_unreadable', message: expect.stringContaining('--format vtt') } });
      expect(JSON.stringify(markdown)).not.toContain('secret words');
    }
  });
});
