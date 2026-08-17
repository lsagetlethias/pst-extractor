/**
 * Return type of the `toJSON()` methods.
 *
 * They hand back the instance itself, sometimes widened with computed values materialized on top
 * of it, which is what `JSON.stringify` then walks.
 *
 * Mapping over `keyof T` keeps the public surface and drops the private members, which matters
 * here: spelling the intersection out instead (`{ computed } & this`) collapses to `never` as soon
 * as inheritance is involved, since a private property then appears in two constituents and
 * TypeScript reduces the whole thing away. Going through `keyof` also keeps the type stable across
 * a class and its subclasses, so `PSTActivity` can keep overriding `PSTMessage.toJSON`.
 */
export type ToJson<T> = { [K in keyof T]: T[K] }
