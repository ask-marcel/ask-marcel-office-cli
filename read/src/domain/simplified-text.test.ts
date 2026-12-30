import { describe, expect, it } from 'bun:test';
import { failedConversionNote, simplifiedField, TOO_MUCH_WORK_NOTE } from './simplified-text.ts';

describe('the field for a text that is not the full markdown', () => {
  it('knows both notes, at the start of a converted text', () => {
    expect(simplifiedField(`${TOO_MUCH_WORK_NOTE}\n\ntext`)).toEqual({ simplified: true });
    expect(simplifiedField(`${failedConversionNote('boom')}\n\ntext`)).toEqual({ simplified: true });
  });

  it('is left out for another note, and for a note further down', () => {
    expect(simplifiedField('> _GFM table conversion failed: boom; tables flattened to paragraphs_\n\ntext')).toEqual({});
    expect(simplifiedField(`He wrote: ${TOO_MUCH_WORK_NOTE}`)).toEqual({});
    expect(simplifiedField(`# Subject\n\n${TOO_MUCH_WORK_NOTE}`)).toEqual({});
  });
});
