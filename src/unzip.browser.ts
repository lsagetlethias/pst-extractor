import pako from 'pako'

/**
 * Browser implementation. `DecompressionStream` would be the native answer but it is asynchronous,
 * and the whole library is synchronous, so pako it is: synchronous and pure JS.
 */
export const unzipSync = (input: Buffer): Buffer => Buffer.from(pako.inflate(input))
