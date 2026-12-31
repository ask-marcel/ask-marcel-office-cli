/*
 * An id that becomes one part of the address of a request. An empty part, `.`
 * and `..` make another address, and `encodeURIComponent` does not change them.
 */
export const isPathId = (value: unknown): value is string => typeof value === 'string' && !/^\.{0,2}$/.test(value);
