/**
 * A value under construction whose optional fields are set one by one before it is handed out as
 * its readonly type; build it from a fresh object only.
 */
export type Writable<T> = { -readonly [K in keyof T]: T[K] };
