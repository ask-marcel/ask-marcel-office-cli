import { describe, expect, it } from 'bun:test';
import { err, ok } from '../../domain/result.ts';
import { createFileSystemFake } from '../../test-helpers/filesystem-fake.ts';
import { persistIfRequested, persistMediaIfRequested } from './output-path.ts';

/*
 * A media answer (`{ count, media: [{ path, base64 }] }`, from the image
 * commands) with no --output-dir goes to stdout. QA 2026-11-26, P2-1: one
 * attachment printed 6 MB of base64. The limit is 1 MB of base64 for the sum
 * of the images.
 */

const image = (name: string, base64Length: number): { readonly path: string; readonly contentType: string; readonly sizeBytes: number; readonly base64: string } => ({
  path: `ppt/media/${name}.png`,
  contentType: 'image/png',
  sizeBytes: Math.floor(base64Length * 0.75),
  base64: 'A'.repeat(base64Length),
});

const mediaAnswer = (media: ReadonlyArray<unknown>): Record<string, unknown> => ({ count: media.length, media });

describe('a media answer with no output flag', () => {
  it('is refused when one image has more than 1 MB of base64', async () => {
    const result = await persistIfRequested(createFileSystemFake(), undefined, mediaAnswer([image('image1', 6_000_000)]));
    expect(result).toEqual(err({ type: 'inline_too_large', base64Length: 6_000_000, inImages: true, imageCount: 1 }));
  });

  it('is refused when many small images total more than 1 MB of base64', async () => {
    const media = Array.from({ length: 12 }, (_, index) => image(`image${index + 1}`, 100_000));
    const result = await persistIfRequested(createFileSystemFake(), undefined, mediaAnswer(media));
    expect(result).toEqual(err({ type: 'inline_too_large', base64Length: 1_200_000, inImages: true, imageCount: 12 }));
  });

  it('is printed unchanged when its images total less than 1 MB of base64', async () => {
    const answer = mediaAnswer([image('image1', 400_000), image('image2', 400_000)]);
    expect(await persistIfRequested(createFileSystemFake(), undefined, answer)).toEqual(ok(answer));
  });

  it('is printed when its images total exactly 1 MB of base64: the limit is more than 1 MB', async () => {
    const answer = mediaAnswer([image('image1', 500_000), image('image2', 500_000)]);
    expect(await persistIfRequested(createFileSystemFake(), undefined, answer)).toEqual(ok(answer));
  });

  it('counts only the entries that hold base64, and keeps an answer with no image', async () => {
    const mixed = mediaAnswer([image('image1', 700_000), { path: 'ppt/media/image2.png', savedTo: '/out/image2.png' }, null, image('image3', 700_000)]);
    expect(await persistIfRequested(createFileSystemFake(), undefined, mixed)).toEqual(err({ type: 'inline_too_large', base64Length: 1_400_000, inImages: true, imageCount: 2 }));
    const empty = { count: 0, media: [], note: 'This message holds no pasted image.' };
    expect(await persistIfRequested(createFileSystemFake(), undefined, empty)).toEqual(ok(empty));
  });
});

describe('an answer that is not a media answer, with no output flag', () => {
  it.each([
    ['nothing', null],
    ['a number', 42],
    ['a list', [{ id: 'a' }]],
    ['a record whose media is not a list', { count: 1, media: 'A'.repeat(1_200_000) }],
  ])('is printed unchanged when it is %s', async (_what, data) => {
    expect(await persistIfRequested(createFileSystemFake(), undefined, data)).toEqual(ok(data));
  });
});

describe('a media answer of more than 1 MB with --output-dir', () => {
  it('goes to the directory, and the answer has savedTo in the place of each base64', async () => {
    const fs = createFileSystemFake();
    const result = await persistMediaIfRequested(fs, '/work/media', mediaAnswer([image('image1', 1_200_000), image('image2', 400_000)]));
    expect(result).toEqual(
      ok({
        count: 2,
        media: [
          { path: 'ppt/media/image1.png', contentType: 'image/png', sizeBytes: 900_000, savedTo: '/work/media/ppt_media_image1.png' },
          { path: 'ppt/media/image2.png', contentType: 'image/png', sizeBytes: 300_000, savedTo: '/work/media/ppt_media_image2.png' },
        ],
      })
    );
    expect(fs.snapshotBytes('/work/media/ppt_media_image1.png')?.length).toBe(900_000);
  });
});
