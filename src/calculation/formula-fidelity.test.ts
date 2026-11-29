import { describe, expect, it, vi } from 'vitest';
import { createWorkbook } from '../model/workbook.js';
import { calculateWorkbook } from './evaluator.js';
import { formatCellValue } from './format.js';
import { resolveUnit } from './unit-resolution.js';
import type { NumericValue } from './values.js';

const exact = (numerator: string, denominator = '1'): NumericValue => ({
  kind: 'number',
  numerator,
  denominator,
  approximate: false,
});
const evaluate = (formula: string) =>
  calculateWorkbook(createWorkbook([[formula]])).worksheets[0].values[0][0];

describe('SE-CALC-1.1, SE-CALC-5.1: formula coercion and coordinate fidelity', () => {
  it('keeps the exact rational and metadata of a numeric VALUE argument', () => {
    const workbook = createWorkbook([['1', '=VALUE(A1)', '=VALUE(1/3)*3']]);
    const source = {
      ...exact('7', '9'),
      approximate: true,
      precision: 48,
      provenance: { price: 'A' },
    };
    workbook.worksheets[0].inputValues = { A1: source };
    expect(calculateWorkbook(workbook).worksheets[0].values[0].slice(1)).toEqual([
      source,
      exact('1'),
    ]);
    expect(evaluate('=VALUE("0.125")')).toEqual(exact('1', '8'));
    expect(evaluate('=VALUE(1 m)')).toMatchObject({ code: '#VALUE!' });
    expect(evaluate('=VALUE(TRUE())')).toMatchObject({ code: '#VALUE!' });
  });
  it('rejects a custom physical kind without a printable unit label', () => {
    const workbook = createWorkbook([['1', '=VALUE(A1)']]);
    workbook.worksheets[0].inputValues = { A1: { ...exact('1', '3'), quantityKind: 'currency' } };
    expect(calculateWorkbook(workbook).worksheets[0].values[0][1]).toMatchObject({
      code: '#VALUE!',
    });
  });
  it.each([
    ['=TRIM("  a  b  ")', 'a b'],
    ['=TRIM("  \u00a0x\u00a0  ")', '\u00a0x\u00a0'],
    ['=TRIM("  \tx  \n  ")', '\tx \n'],
    ['=ROW(B5:B3)', '3'],
    ['=ROW(4:5)', '4'],
    ['=COLUMN(D:C)', '3'],
    ['=ROW(A:C)', '1'],
    ['=COLUMN(4:5)', '1'],
    ['=ROW(Missing!2:3)', '#REF!'],
  ])('evaluates %s as %s', (formula, expected) => {
    expect(formatCellValue(evaluate(formula))).toBe(expected);
  });
  it('matches criteria in a mixed range with error cells', () => {
    const workbook = createWorkbook([
      ['=1/0', '7'],
      ['hello', '2'],
      ['5', '3'],
      ['=MISSINGNAME()', '4'],
      [
        '=COUNTIF(A1:A4,"hello")',
        '=COUNTIF(A1:A4,"#div/0!")',
        '=COUNTIF(A1:A4,"<>hello")',
        '=COUNTIF(A1:A4,"h*")',
        '=COUNTIF(A1:A4,"<z")',
        '=SUMIF(A1:A4,5,B1:B4)',
        '=COUNTIF(A1:A4,NA())',
        '=COUNTIF(A1:A4,"#NAME?")',
      ],
    ]);
    expect(
      calculateWorkbook(workbook).worksheets[0].values[4].map((v) => formatCellValue(v)),
    ).toEqual(['1', '1', '3', '1', '1', '3', '#N/A', '1']);
  });
  it('treats a one-cell criteria or output range like a rectangle of the same size', () => {
    const workbook = createWorkbook([
      ['=1/0', 'other'],
      [
        '=COUNTIF(A1,"#DIV/0!")',
        '=COUNTIF(A1:A1,"#DIV/0!")',
        '=COUNTIF(A1,"other")',
        '=SUMIF(B1,"x",A1)',
        '=SUMIF(B1,"other",A1)',
        '=COUNTIFS(A1,"#DIV/0!",B1,"other")',
        '=COUNTIF(B1,A1)',
        '=COUNTIF(Missing!A1,"#REF!")',
      ],
    ]);
    expect(
      calculateWorkbook(workbook).worksheets[0].values[1].map((v) => formatCellValue(v)),
    ).toEqual(['1', '1', '0', '0', '#DIV/0!', '1', '#DIV/0!', '#REF!']);
  });
  it('counts blanks, empty strings, errors and repeated references without numeric conversion', () => {
    const workbook = createWorkbook([
      [null, '=""', '=NA()', false, '4'],
      ['=COUNT(A1:E1,A1:E1)', '=COUNTA(A1:E1,A1:E1)', '=COUNTBLANK(A1:E1,A1:E1)', '=COUNTBLANK()'],
    ]);
    expect(
      calculateWorkbook(workbook).worksheets[0].values[1].map((v) => formatCellValue(v)),
    ).toEqual(['2', '8', '4', '#VALUE!']);
  });
  it('reads integral rational arguments by value and rejects genuine fractions', () => {
    const workbook = createWorkbook([
      ['zero', 'two', 'half', '=IF(A1,1,0)', '=RIGHT("abc",B1)', '=RIGHT("abc",C1)'],
    ]);
    workbook.worksheets[0].inputValues = {
      A1: exact('-0', '7'),
      B1: exact('4', '2'),
      C1: exact('3', '2'),
    };
    expect(calculateWorkbook(workbook).worksheets[0].values[0].slice(3)).toEqual([
      exact('0'),
      'bc',
      { kind: 'error', code: '#NUM!' },
    ]);
  });
});

describe('SE-CALC-4.1: single-unit conversion and calendar clock', () => {
  it('preserves physical kinds and affine offsets on single unit terms', () => {
    expect(resolveUnit('kJ').quantityKind).toBe('energy');
    expect(resolveUnit('MHz').quantityKind).toBe('frequency');
    expect(resolveUnit('°C^1')).toEqual(resolveUnit('°C'));
    expect(resolveUnit('°C/s').offset).toEqual(exact('0'));
  });
  it.each([
    ['1899-12-31T12:00:00Z', '0', '0.5'],
    ['1899-12-30T12:00:00Z', '#NUM!', '#NUM!'],
  ])('uses the actual host date at the start of the serial calendar (%s)', (iso, today, now) => {
    const result = calculateWorkbook(
      createWorkbook([['=TODAY()', '=NOW()']]),
      {},
      { now: () => new Date(iso) },
    );
    expect(result.worksheets[0].values[0].map((v) => formatCellValue(v))).toEqual([today, now]);
  });
  it('extracts the zoned clock once for the calculation pass', () => {
    const parts = vi.spyOn(Intl.DateTimeFormat.prototype, 'formatToParts');
    try {
      const result = calculateWorkbook(
        createWorkbook([['=TODAY()', '=NOW()', '=TODAY()']]),
        { timeZone: 'America/New_York' },
        { now: () => new Date('1900-01-02T04:30:00Z') },
      );
      expect(result.worksheets[0].values[0]).toEqual([exact('1'), exact('95', '48'), exact('1')]);
      expect(parts).toHaveBeenCalledTimes(1);
    } finally {
      parts.mockRestore();
    }
  });
});
