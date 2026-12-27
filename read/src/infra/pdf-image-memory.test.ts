import { describe, expect, it } from 'bun:test';
import { deflateSync } from 'node:zlib';
import { extractPdfImages } from './pdf-image-extractor.ts';

/* A long scan must not have the pixels of all its pages in memory at the same time. */

const WIDTH = 1000;
const HEIGHT = 1000;
const PAGE_BYTES = WIDTH * HEIGHT * 3;
const PAGES = 8;

const object = (id: number, head: string, stream?: Uint8Array): Buffer =>
  Buffer.concat([Buffer.from(`${id} 0 obj\n${head}\n`), ...(stream === undefined ? [] : [Buffer.from('stream\n'), stream, Buffer.from('\nendstream\n')]), Buffer.from('endobj\n')]);

// One empty picture of 3 MB of pixels on each page. There is no table of offsets: pdfjs then looks for the objects.
const scan = (): Uint8Array => {
  const pixels = deflateSync(Buffer.alloc(PAGE_BYTES));
  const paint = Buffer.from('q 100 0 0 100 0 0 cm /Im0 Do Q');
  const ids = Array.from({ length: PAGES }, (_, index) => 3 + index * 3);
  const pages = ids.flatMap((id) => [
    object(id, `<</Type/Page/Parent 2 0 R/MediaBox[0 0 100 100]/Contents ${id + 1} 0 R/Resources<</XObject<</Im0 ${id + 2} 0 R>>>>>>`),
    object(id + 1, `<</Length ${paint.length}>>`, paint),
    object(id + 2, `<</Type/XObject/Subtype/Image/Width ${WIDTH}/Height ${HEIGHT}/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/FlateDecode/Length ${pixels.length}>>`, pixels),
  ]);
  const kids = ids.map((id) => `${id} 0 R`).join(' ');
  return new Uint8Array(
    Buffer.concat([
      Buffer.from('%PDF-1.7\n'),
      object(1, '<</Type/Catalog/Pages 2 0 R>>'),
      object(2, `<</Type/Pages/Kids[${kids}]/Count ${PAGES}>>`),
      ...pages,
      Buffer.from('trailer\n<</Root 1 0 R>>\n%%EOF'),
    ])
  );
};

const heldNow = (): number => {
  Bun.gc(true);
  return process.memoryUsage().arrayBuffers;
};

describe('the memory of a scanned PDF', () => {
  it('holds the pixels of a page only while it reads that page', async () => {
    const held: number[] = [];
    const read = await extractPdfImages(scan(), () => {
      held.push(heldNow());
      return true;
    });
    expect(read.ok && read.value.length).toBe(PAGES);
    expect((held.at(-1) ?? 0) - (held[1] ?? 0)).toBeLessThan(2 * PAGE_BYTES);
  });
});
