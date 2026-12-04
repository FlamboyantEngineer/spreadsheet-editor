import { describe, expect, it } from 'vitest';
import { ownEntry } from './own-entry.js';

describe('ownEntry', () => {
  const table = { SUM: 'sum', '&': '&amp;' } satisfies Readonly<Record<string, string>>;
  it('returns the entry stored under a key', () => {
    expect(ownEntry(table, 'SUM')).toBe('sum');
    expect(ownEntry(table, '&')).toBe('&amp;');
  });
  it('ignores keys inherited from Object.prototype', () => {
    expect(ownEntry(table, 'constructor')).toBeUndefined();
    expect(ownEntry(table, 'toString')).toBeUndefined();
    expect(ownEntry(table, '__proto__')).toBeUndefined();
  });
});
