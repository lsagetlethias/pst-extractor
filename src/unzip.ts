import * as zlib from 'zlib'

/**
 * Node implementation, backed by the platform's own zlib.
 *
 * Bundlers pick up `unzip.browser.ts` instead through the `browser` field of package.json, because
 * `zlib` does not exist there. The substitution has to happen at this level rather than aliasing
 * `zlib` itself: the browser replacement is pako, whose API differs.
 */
export const unzipSync = (input: Buffer): Buffer => zlib.unzipSync(input)
