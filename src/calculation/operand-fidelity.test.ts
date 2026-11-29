import { describe, expect, it, vi } from 'vitest';
import { createWorkbook } from '../model/workbook.js';
import { calculateWorkbook } from './evaluator.js';
import { formatCellValue } from './format.js';
import { assertCalculationResult, createHttpCalculator, handleCalculationRequest } from './http.js';
import type { NumericValue } from './values.js';

const number = (numerator: string): NumericValue => ({
  kind: 'number',
  numerator,
  denominator: '1',
  approximate: false,
});
const formatted = (rows: Parameters<typeof createWorkbook>[0]) =>
  calculateWorkbook(createWorkbook(rows))
    .worksheets[0].values.at(-1)
    ?.map((value) => formatCellValue(value));

describe('SE-CALC-1.1, SE-CALC-4.1: scalar inputs retain their numeric meaning', () => {
  it('accepts an explicit dimensionless SI vector wherever a scalar is required', () => {
    const workbook = createWorkbook([
      ['2'],
      [
        '=CHOOSE(A1,"x","yes")',
        '=INDEX(A1:A2,A1-1)',
        '=CONVERT(A1,"m","cm")',
        '=TEXT(A1,"0.00")',
        '=EVEN(A1)',
        '=DATE(1900,1,A1)',
        '=DAY(A1)',
        '=TIME(0,0,A1)*86400',
        '=INDEX(B1:C1,1,A1)',
      ],
    ]);
    workbook.worksheets[0].inputValues = {
      A1: { ...number('2'), dimension: [0, 0, 0, 0, 0, 0, 0] },
    };
    const values = calculateWorkbook(workbook).worksheets[0].values[1];
    expect(values.map((v) => formatCellValue(v))).toEqual([
      'yes',
      '2',
      '200',
      '2.00',
      '2',
      '2',
      '2',
      '2',
      '',
    ]);
  });
  it('applies a formula cell’s input unit to a dimensionless canonical value while retaining raw authored metadata', () => {
    const workbook = createWorkbook([['2', '=A1']]);
    workbook.worksheets[0].inputValues = {
      A1: { ...number('2'), dimension: [0, 0, 0, 0, 0, 0, 0] },
    };
    workbook.worksheets[0].formats = { B1: { kind: 'unit', unit: 'cm', inputUnit: 'cm' } };
    const result = calculateWorkbook(workbook).worksheets[0].values[0];
    expect(result[0]).toEqual(workbook.worksheets[0].inputValues.A1);
    expect(result[1]).toMatchObject({
      numerator: '1',
      denominator: '50',
      dimension: [1, 0, 0, 0, 0, 0, 0],
    });
  });
  it('rejects zero-axis physical kinds in EVEN and ODD', () => {
    const workbook = createWorkbook([['3', '=EVEN(A1)', '=ODD(A1)']]);
    workbook.worksheets[0].inputValues = { A1: { ...number('3'), quantityKind: 'currency' } };
    expect(
      calculateWorkbook(workbook)
        .worksheets[0].values[0].slice(1)
        .map((v) => formatCellValue(v)),
    ).toEqual(['#VALUE!', '#VALUE!']);
  });
  it('computes a small day fraction exactly after large hour and minute terms cancel', () => {
    expect(
      formatted([
        [
          '=TIME(100000000000002,-6000000000000100,1)*86400',
          '=TIME(0,0,-1)',
          '=TIME(100000000000002,0,0)',
        ],
      ]),
    ).toEqual(['1201', '#NUM!', '#NUM!']);
  });
});

describe('SE-CALC-2.1, SE-CALC-5.1: lookup, aggregate and lazy operand rules', () => {
  it('requires a complete Unicode scalar for UNICODE and accepts a supplementary character', () => {
    expect(
      formatted([
        ['\ud800', '\udc00', '😀', 'a\ud800'],
        ['=UNICODE(A1)', '=UNICODE(B1)', '=UNICODE(C1)', '=UNICODE(D1)'],
      ]),
    ).toEqual(['#VALUE!', '#VALUE!', '128512', '#VALUE!']);
  });
  it('distinguishes directly supplied MEDIAN operands from referenced cells', () => {
    expect(
      formatted([
        ['4', true, "'8", 'not numeric'],
        [
          '=MEDIAN(TRUE(),3)',
          '=MEDIAN("4",2)',
          '=MEDIAN("bad",2)',
          '=MEDIAN(A1:D1)',
          '=MEDIAN(B1,3)',
          '=MEDIAN(C1,2)',
          '=MEDIAN(1/3,2/3)',
          '=MEDIAN(NA(),2)',
        ],
      ]),
    ).toEqual(['2', '3', '#VALUE!', '4', '3', '2', '0.5', '#N/A']);
  });
  it('looks up values within the search type and skips empty cells when matching zero', () => {
    expect(
      formatted([
        ['1', 'cc', null],
        ['2', 'bb', '0'],
        ['3', 'aa', '1'],
        [
          '=MATCH("z",A1:A3,1)',
          '=MATCH(9,B1:B3,-1)',
          '=VLOOKUP("z",A1:C3,3,TRUE())',
          '=HLOOKUP("z",A1:A3,2,TRUE())',
          '=MATCH(0,C1:C3,0)',
          '=MATCH(2.5,A1:A3,1)',
          '=MATCH("ba",B1:B3,-1)',
          '=VLOOKUP(2,A1:B3,2,FALSE())',
        ],
      ]),
    ).toEqual(['#N/A', '#N/A', '#N/A', '#N/A', '2', '2', '2', 'bb']);
  });
  it('stops SWITCH before evaluating match candidates when the host target is already an error', () => {
    const callback = vi.fn((name: string) => {
      if (name === 'TARGET') return { kind: 'error', code: '#N/A' } as const;
      throw new Error('unreachable');
    });
    const result = calculateWorkbook(
      createWorkbook([['=SWITCH(TARGET(),ALTERNATIVE(),1,0)']]),
      {},
      { callFunction: callback },
    );
    expect(result.worksheets[0].values[0][0]).toMatchObject({ code: '#N/A' });
    expect(callback.mock.calls.map(([name]) => name)).toEqual(['TARGET']);
  });
});

describe('SE-CALC-3.1: bounded host captures remain transportable', () => {
  it('keeps native and HTTP results usable alongside an oversized captured operand name', async () => {
    const allowed = 'n'.repeat(256);
    const workbook = createWorkbook([['={{' + allowed + '}}', '={{' + allowed + 'x}}', '=2+3']]);
    const host = { readName: () => number('12') };
    const native = calculateWorkbook(workbook, {}, host);
    expect(() => assertCalculationResult(native, workbook)).not.toThrow();
    expect(native.worksheets[0].values[0].map((v) => formatCellValue(v))).toEqual([
      '12',
      '#LIMIT!',
      '5',
    ]);
    expect(Object.values(native.context?.operands ?? {}).map((entry) => entry.name)).toEqual([
      allowed,
    ]);
    const remote = createHttpCalculator('http://localhost/calculate', {
      fetch: (async (url, init) =>
        handleCalculationRequest(new Request(url, init), { host })) as typeof fetch,
    });
    await expect(remote.calculate(workbook)).resolves.toEqual(native);
  });
});
