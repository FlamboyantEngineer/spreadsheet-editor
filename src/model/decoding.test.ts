import { runInNewContext } from 'node:vm';
import { describe, expect, it } from 'vitest';
import { isBoolean, isDate, isNumber, isObject, isString } from './decoding.js';

describe('decoding predicates', () => {
  const samples = ['text', '', 0, Number.NaN, true, false, null, undefined, {}, [], () => 1];
  it('accept exactly the values of their type', () => {
    expect(samples.filter(isString)).toEqual(['text', '']);
    expect(samples.filter(isNumber)).toEqual([0, Number.NaN]);
    expect(samples.filter(isBoolean)).toEqual([true, false]);
    expect(samples.filter(isObject)).toEqual([{}, []]);
  });

  it('recognise dates from another realm and nothing that only looks like one', () => {
    const foreign: unknown = runInNewContext('new Date(0)');
    const lookalike = { getTime: () => 0, [Symbol.toStringTag]: 'Day' };
    expect([new Date(0), foreign, lookalike, '1970-01-01', 0].filter(isDate)).toHaveLength(2);
  });
});
