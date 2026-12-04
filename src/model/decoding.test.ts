import { describe, expect, it } from 'vitest';
import { isBoolean, isNumber, isObject, isString } from './decoding.js';

describe('decoding predicates', () => {
  const samples = ['text', '', 0, Number.NaN, true, false, null, undefined, {}, [], () => 1];
  it('accept exactly the values of their type', () => {
    expect(samples.filter(isString)).toEqual(['text', '']);
    expect(samples.filter(isNumber)).toEqual([0, Number.NaN]);
    expect(samples.filter(isBoolean)).toEqual([true, false]);
    expect(samples.filter(isObject)).toEqual([{}, []]);
  });
});
