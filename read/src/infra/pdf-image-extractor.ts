import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from './graph-client.ts';
import type { MediaPart } from './ooxml-media-extractor.ts';
import { encodePng } from './png-encode.ts';

/**
 * Extract embedded raster images from a PDF via unpdf (a pure-JS pdfjs build — no
 * native deps, runs under Bun). unpdf walks each page's painted image XObjects and
 * returns *decoded* pixels, which we PNG-encode.
 *
 * Scope note: this is page-oriented — it sees images AS PAINTED on each page. It does
 * NOT reach OCG/layer-hidden images, unpainted/orphan XObjects, or the full uncropped
 * original behind a clipped image; capturing those needs an object-graph walk (a much
 * heavier dependency). Every page is walked (PDF has no "hidden page" concept) unless
 * `includePage` narrows the walk, which also skips decoding the pages left out.
 *
 * A scan at 300 dpi has about 25 MB of pixels on each page, and pdfjs keeps them for the
 * life of the document. So each page gives its pixels back as soon as its images are PNG
 * files: only one page of pixels is in memory at a time, however long the scan is.
 *
 * `try/catch` is permitted here per the infra-boundary rule: pdfjs throws on malformed
 * input and we translate that into a Result rather than letting it escape.
 */
const extractPdfImages = async (bytes: Uint8Array, includePage: (page: number) => boolean = () => true): Promise<Result<ReadonlyArray<MediaPart>, GraphError>> => {
  try {
    const { extractImages, getDocumentProxy } = await import('unpdf');
    const doc = await getDocumentProxy(bytes);
    try {
      const parts: Array<MediaPart> = [];
      for (let page = 1; page <= doc.numPages; page += 1) {
        if (!includePage(page)) continue;
        for (const image of await extractImages(doc, page)) {
          const { buffer, byteOffset, byteLength } = image.data;
          const png = encodePng({ width: image.width, height: image.height, channels: image.channels, data: new Uint8Array(buffer, byteOffset, byteLength) });
          parts.push({ path: `pdf/page${page}/${image.key}.png`, bytes: png });
        }
        (await doc.getPage(page)).cleanup();
      }
      return ok(parts);
    } finally {
      await doc.destroy();
    }
  } catch (e) {
    return err({ type: 'api_error', status: 500, message: `pdf image extraction failed: ${e instanceof Error ? e.message : String(e)}` });
  }
};

export { extractPdfImages };
