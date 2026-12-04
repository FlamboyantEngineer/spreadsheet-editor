/**
 * The entry stored under `key` in a lookup table. Keys come from formulas, files and the host,
 * so inherited `Object.prototype` members such as `constructor` are not entries.
 */
export function ownEntry<T>(table: Readonly<Record<string, T>>, key: string): T | undefined {
  return Object.hasOwn(table, key) ? table[key] : undefined;
}
