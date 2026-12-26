import { expect, it } from 'bun:test';
import { crc32, inflateSync } from 'node:zlib';
import { encodePng } from './png-encode.ts';

it('a picture has each part at its place, with its length before it and its check sum behind it', () => {
  const [width, height] = [300, 200];
  const data = Uint8Array.from({ length: width * height * 3 }, (_, at) => (at * at * 31 + (at >> 7)) % 251);
  const png = Buffer.from(encodePng({ width, height, channels: 3, data }));

  const names: string[] = [];
  let at = 8;
  while (at < png.length) {
    const length = png.readUInt32BE(at);
    names.push(png.toString('latin1', at + 4, at + 8));
    expect(png.readUInt32BE(at + 8 + length)).toBe(crc32(png.subarray(at + 4, at + 8 + length)));
    at += 12 + length;
  }
  expect(at).toBe(png.length);
  expect(names).toEqual(['IHDR', 'IDAT', 'IEND']);

  // Behind the head of 33 bytes: the lines of the picture, each with a 0 before it.
  const lines = inflateSync(png.subarray(41, 41 + png.readUInt32BE(33)));
  const stride = width * 3;
  const back = Buffer.concat(Array.from({ length: height }, (_, row) => lines.subarray(row * (stride + 1) + 1, (row + 1) * (stride + 1))));
  expect(back.equals(Buffer.from(data))).toBe(true);
});
