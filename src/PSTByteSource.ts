/**
 * Positional byte source backing a PSTFile.
 *
 * The library is entirely synchronous, so any implementation must be too. Passing one lets a host
 * decide where the bytes come from without the library ever holding the whole file: a file
 * descriptor in Node, or a `File` read through `FileReaderSync` inside a Web Worker.
 */
export interface PSTByteSource {
  /** Total size of the underlying PST, in bytes. */
  readonly size: number

  /** Optional human readable name, surfaced through PSTFile.pstFilename. */
  readonly name?: string

  /**
   * Copy `length` bytes starting at `position` into `buffer` (at offset 0).
   * Must always fill the requested length, zero-padding past EOF, and return it.
   */
  read(buffer: Buffer, length: number, position: number): number

  close?(): void
}

export const isPSTByteSource = (value: unknown): value is PSTByteSource =>
  typeof value === 'object' &&
  value !== null &&
  typeof (value as PSTByteSource).read === 'function' &&
  typeof (value as PSTByteSource).size === 'number'
