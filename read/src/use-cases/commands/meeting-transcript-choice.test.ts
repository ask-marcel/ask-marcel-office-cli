import { describe, expect, it } from 'bun:test';
import type { Transcript } from './meeting-transcript-choice.ts';
import { chooseTranscript, readTranscripts } from './meeting-transcript-choice.ts';

// Which transcript of a recording is taken. Pure rules with many branches, so
// they are tested on their own; meeting-transcript.test.ts runs the command.

const at = (day: number): number => Date.UTC(2030, 0, day);
const EN: Transcript = { id: 't-en', language: 'en-US', created: at(1) };
const FR: Transcript = { id: 't-fr', language: 'fr-FR', created: at(2) };
const FR_CA: Transcript = { id: 't-ca', language: 'fr-CA', created: at(3) };

const refusal = (transcripts: ReadonlyArray<Transcript>, asked: string): string => {
  const choice = chooseTranscript(transcripts, asked);
  if (choice.ok) throw new Error('expected a refusal');
  expect(choice.error).toMatchObject({ type: 'validation_error', code: 'transcript_language_not_found' });
  return choice.error.message;
};

describe('the transcripts that SharePoint lists', () => {
  it('are read with their id, their language and their date, and nothing else', () => {
    const secret = { temporaryDownloadUrl: 'https://contoso-my.sharepoint.com/x?tempauth=eyJleaked-secret', displayName: 'Weekly sync' };
    const value = [{ id: 't-en', languageTag: 'en-US', createdDateTime: '2030-01-01T00:00:00Z', ...secret }, { id: 't-1', languageTag: '' }, { id: 't-2' }];
    expect(readTranscripts({ value })).toEqual({ ok: true, value: [EN, { id: 't-1', language: 'unknown language' }, { id: 't-2', language: 'unknown language' }] });
  });

  it('have an unknown language when SharePoint gives a text that is not a language tag', () => {
    for (const languageTag of ['https://x/?tempauth=eyJ', 'fr-FR\n', 'fr FR', 7]) {
      expect(readTranscripts({ value: [{ id: 't-1', languageTag }] })).toEqual({ ok: true, value: [{ id: 't-1', language: 'unknown language' }] });
    }
  });

  it('leaves out an entry with no id, and says that there is no transcript when none is left', () => {
    for (const value of [[], [null, 'x', {}, { id: 7 }]]) {
      expect(readTranscripts({ value })).toMatchObject({ ok: false, error: { type: 'api_error', status: 404, code: 'no_transcript' } });
    }
  });

  it('are an error when an id would lead to another address, also next to a good one', () => {
    for (const id of ['', '.', '..']) {
      for (const value of [[{ id }], [{ id: 't-en' }, { id }]]) {
        expect(readTranscripts({ value })).toMatchObject({ ok: false, error: { type: 'api_error', status: 502, code: 'transcript_unreadable' } });
      }
    }
    expect(readTranscripts({ value: [{ id: '...' }, { id: 'a..' }, { id: '..b' }] }).ok).toBe(true);
  });

  it('are an error when the answer is not a list', () => {
    for (const answer of [undefined, null, 'x', {}, { value: 'x' }]) {
      expect(readTranscripts(answer)).toMatchObject({
        ok: false,
        error: { type: 'api_error', status: 502, code: 'transcript_unreadable', message: expect.stringContaining('a list of transcripts') },
      });
    }
  });
});

describe('the transcript that is taken', () => {
  it('is the only one there is, with no note', () => {
    expect(chooseTranscript([EN], undefined)).toEqual({ ok: true, value: { id: 't-en' } });
    expect(chooseTranscript([EN], 'EN-us')).toEqual({ ok: true, value: { id: 't-en' } });
  });

  it('is the earliest one when no language is asked, and the note lists every language and names the one used', () => {
    expect(chooseTranscript([FR, EN], undefined)).toEqual({
      ok: true,
      value: { id: 't-en', note: '2 transcripts: fr-FR, en-US (used, the earliest). Pass --language to choose.' },
    });
  });

  it('is the first of the list when one of them has no date', () => {
    const undated: Transcript = { id: 't-de', language: 'de-DE' };
    for (const list of [
      [FR, EN, undated],
      [FR, undated, EN],
    ]) {
      expect(chooseTranscript(list, undefined)).toMatchObject({ ok: true, value: { id: 't-fr', note: expect.stringContaining('fr-FR (used, the first of the list)') } });
    }
  });

  it('is the one in the language asked: the exact tag in any case, else the one tag that starts with it', () => {
    for (const asked of ['fr-FR', 'FR-fr', 'fr']) {
      expect(chooseTranscript([EN, FR], asked)).toEqual({
        ok: true,
        value: { id: 't-fr', note: '2 transcripts: en-US, fr-FR (used, the language you asked for). Pass --language to choose.' },
      });
    }
  });

  it('is the earliest of two in the same language, so a second session of the meeting does not block the command', () => {
    const second: Transcript = { id: 't-en-2', language: 'en-US', created: at(9) };
    expect(chooseTranscript([second, EN, FR], 'en-US')).toEqual({
      ok: true,
      value: { id: 't-en', note: '3 transcripts: en-US, en-US (used, the earliest), fr-FR. Pass --language to choose.' },
    });
  });

  it('is found when two tags of one language differ only in case', () => {
    const lower: Transcript = { id: 't-low', language: 'fr-fr', created: at(1) };
    for (const asked of ['fr-FR', 'fr']) expect(chooseTranscript([FR, lower, EN], asked)).toMatchObject({ ok: true, value: { id: 't-low' } });
  });

  it('is an error that lists the languages when the start of a tag fits two of them', () => {
    expect(refusal([EN, FR, FR_CA], 'fr')).toBe('--language: more than one transcript is in that language: fr-FR, fr-CA. Give the full tag.');
  });

  it('is an error that lists the languages there are, each one once, when none fits, and a part of a word does not fit', () => {
    for (const asked of ['de', 'e', 'en-U']) {
      expect(refusal([EN, { ...EN, id: 't-3' }, FR], asked)).toBe('--language: no transcript in that language. This recording has: en-US, fr-FR.');
    }
  });
});
