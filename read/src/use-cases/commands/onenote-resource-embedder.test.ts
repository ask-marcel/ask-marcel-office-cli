import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { embedOnenoteResources } from './onenote-resource-embedder.ts';

const RESOURCE = 'https://graph.microsoft.com/v1.0/me/onenote/resources/r1/$value';
const IMAGE = `<p><img src="${RESOURCE}"></p>`;

const embedded = async (html: string, answer: unknown): Promise<string> => embedOnenoteResources(fakeReadGraph({ getBinary: async () => ok(answer) }), html);

describe('an image of a OneNote page', () => {
  it('keeps its address when the answer has no bytes or no type, never "undefined" as the picture', async () => {
    for (const answer of [{ contentType: 'image/png', size: 3 }, { base64: 'AQID', size: 3 }, { contentType: 7, base64: 'AQID' }, { contentType: 'image/png', base64: 7 }, {}]) {
      expect([answer, await embedded(IMAGE, answer)]).toEqual([answer, IMAGE]);
    }
  });

  it('is put in the page when the answer has both', async () => {
    expect(await embedded(IMAGE, { contentType: 'image/png', size: 3, base64: 'AQID' })).toBe('<p><img src="data:image/png;base64,AQID"></p>');
  });
});

describe('a file on a OneNote page', () => {
  it('is named also when its element holds other attributes before and after its address', async () => {
    const file = `<object type="application/pdf" id="o1" data="${RESOURCE}" data-attachment="Offer.pdf" width="10"></object>`;

    expect(await embedded(`<p>See</p>${file}<p>end</p>`, {})).toBe('<p>See</p><p>[OneNote attachment: Offer.pdf (application/pdf)]</p><p>end</p>');
  });

  it('is named also with a line break before its end tag', async () => {
    expect(await embedded(`<object data="${RESOURCE}" data-attachment="Plan.xlsx">\n  </object>`, {})).toBe('<p>[OneNote attachment: Plan.xlsx]</p>');
  });

  it('is named also when its element has no end tag, and the text after it stays', async () => {
    expect(await embedded(`<object data="${RESOURCE}" data-attachment="Plan.xlsx"><p>end</p>`, {})).toBe('<p>[OneNote attachment: Plan.xlsx]</p><p>end</p>');
  });
});
