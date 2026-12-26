/**
 * Encode raw bytes to standard base64.
 *
 * No text is built letter by letter: that took about 38 bytes of memory for
 * each byte, and a large CSV that Microsoft sends as text comes through here.
 * The buffer is only looked at, not copied, and the offset keeps a view into a
 * larger buffer right.
 *
 * Callers that need base64url apply the `+`/`/`/`=` transform themselves.
 */
export const bytesToBase64 = (bytes: Uint8Array): string => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('base64');
