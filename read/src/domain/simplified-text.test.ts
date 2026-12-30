import { describe, expect, it } from 'bun:test';
import { failedConversionNote, simplifiedField, TOO_MUCH_WORK_NOTE } from './simplified-text.ts';

describe('the field for a text that is not the full markdown', () => {
  it('knows both notes, also below a header', () => {
    expect(simplifiedField(`${TOO_MUCH_WORK_NOTE}\n\ntext`)).toEqual({ simplified: true });
    expect(simplifiedField(`# Subject\n\n${failedConversionNote('boom')}\n\ntext`)).toEqual({ simplified: true });
  });

  it('is left out for another note, and for the words in the middle of a line', () => {
    expect(simplifiedField('> _GFM table conversion failed: boom; tables flattened to paragraphs_\n\ntext')).toEqual({});
    expect(simplifiedField(`He wrote: ${TOO_MUCH_WORK_NOTE}`)).toEqual({});
  });
});
