import { Decimal } from 'decimal.js';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, type Workbook } from '../model/workbook.js';
import { calculateWorkbook } from './evaluator.js';
import { formatCellValue } from './format.js';
import { createArithmetic } from './rational.js';
import { assertNumericValue, isNumeric, type NumericValue } from './values.js';

const calculate = (formula: string) =>
  calculateWorkbook(createWorkbook([[formula]])).worksheets[0].values[0][0];
const exact = (numerator: string, denominator = '1'): NumericValue => ({
  kind: 'number',
  numerator,
  denominator,
  approximate: false,
});

/** The workbook's calculation and how long it took. */
function time(workbook: Workbook) {
  const started = performance.now(),
    result = calculateWorkbook(workbook);
  return { elapsed: performance.now() - started, result };
}

describe('SE-CALC-1.1: exact arithmetic', () => {
  it('reads a formula whose value is empty as empty, not as an error', () => {
    const [values] = calculateWorkbook(
      createWorkbook([['=B1', '=C1', null, '=B1&"x"']]),
    ).worksheets;
    expect(values.values[0][0]).not.toBe('#ERROR!');
    expect(values.values[0][3]).toBe('x');
  });
  it('preserves 1E-25, near-one values, and their cancellation', () => {
    const workbook = createWorkbook([['1E-25', '=1-A1', '=1-B1', '=C1=A1', '=B1=1']]);
    const [small, nearOne, recovered, same, rounded] =
      calculateWorkbook(workbook).worksheets[0].values[0];
    expect(small).toEqual(exact('1', '10000000000000000000000000'));
    expect(nearOne).toEqual(exact('9999999999999999999999999', '10000000000000000000000000'));
    expect(recovered).toEqual(small);
    expect(same).toBe(true);
    expect(rounded).toBe(false);
    expect(formatCellValue(nearOne)).toBe('0.9999999999999999999999999');
    expect(formatCellValue(small)).toBe('1e-25');
  });
  it('cancels far beyond the decimal approximation precision', () => {
    expect(calculate('=(1-(1-1E-250))/1E-250')).toEqual(exact('1'));
    expect(calculate('=1/3*3')).toEqual(exact('1'));
    expect(calculate('=0.1+0.2')).toEqual(exact('3', '10'));
    expect(calculate('=9007199254740993+1')).toEqual(exact('9007199254740994'));
  });
  it('rounds only when explicitly requested, or when formatting a copy', () => {
    const third = calculate('=1/3');
    expect(third).toEqual(exact('1', '3'));
    expect(formatCellValue(third, { significantDigits: 3 })).toBe('0.333');
    expect(third).toEqual(exact('1', '3'));
    expect(calculate('=ROUND(1/3,2)')).toEqual(exact('33', '100'));
    expect(calculate('=ROUND(-2.5,0)')).toEqual(exact('-3'));
    expect(calculate('=INT(-1/3)')).toEqual(exact('-1'));
    expect(calculate('=MOD(-5,3)')).toEqual(exact('1'));
  });
  it('keeps integer powers and perfect square roots exact', () => {
    expect(calculate('=2^-3')).toEqual(exact('1', '8'));
    expect(calculate('=SQRT(4/9)')).toEqual(exact('2', '3'));
    expect(calculate('=25%')).toEqual(exact('1', '4'));
  });
  it('marks approximations and propagates the mark to dependents', () => {
    const values = calculateWorkbook(createWorkbook([['=SQRT(2)', '=A1*A1']]), {
      precision: 64,
    }).worksheets[0].values[0].filter(isNumeric);
    expect(values).toHaveLength(2);
    expect(values.every((value) => value.approximate && value.precision === 64)).toBe(true);
    expect(formatCellValue(values[0], { significantDigits: 16 })).toBe('≈1.414213562373095');
    expect(formatCellValue(calculate('=SIN(1)'))).toMatch(/^≈0\.841470/);
    expect(calculate('=SQRT(-1)')).toEqual({ kind: 'error', code: '#NUM!' });
  });
  it('counts magnitude digits for both signs in inputs, exact powers and reciprocals', () => {
    const atLimit = '1' + '0'.repeat(31),
      tooLarge = atLimit + '0',
      power = '3833759992447475122176';
    const values = calculateWorkbook(
      createWorkbook([['=1e31', '=-1e31', '=1e32', '=-1e32', '=12^20', '=(-12)^20', '=(-12)^-20']]),
      { maxIntegerDigits: 32 },
    ).worksheets[0].values[0];
    const limit = { kind: 'error', code: '#LIMIT!' };
    expect(values).toEqual([
      exact(atLimit),
      exact('-' + atLimit),
      limit,
      limit,
      exact(power),
      exact(power),
      exact('1', power),
    ]);
    for (const sign of ['', '-']) {
      expect(() => assertNumericValue(exact(sign + atLimit), 32)).not.toThrow();
      expect(() => assertNumericValue(exact(sign + tooLarge), 32)).toThrow(TypeError);
    }
  });
  it('keeps powers and perfect roots of unreduced host values exact', () => {
    const workbook = createWorkbook([['1', '2', '0.5', '=A1^2', '=(-3)^B1', '=SQRT(C1)']]);
    workbook.worksheets[0].inputValues = {
      A1: exact('10000000000000000', '10000000000000000'),
      B1: exact('4', '2'),
      C1: exact('2', '8'),
    };
    expect(
      calculateWorkbook(workbook, { maxIntegerDigits: 32 }).worksheets[0].values[0].slice(3),
    ).toEqual([exact('1'), exact('9'), exact('1', '2')]);
  });
  it('rounds significant digits once, including exact half-even ties', () => {
    for (const [number, expected] of [
      ['1.4500000000000000001', '1.5'],
      ['1.45', '1.4'],
      ['1.4499999999999999999', '1.4'],
      ['1.5499999999999999999', '1.5'],
      ['-1.4500000000000000001', '-1.5'],
    ])
      expect(formatCellValue(calculate('=' + number), { significantDigits: 2 })).toBe(expected);
  });
  it('honors current decimal notation thresholds at the default display precision', () => {
    const toExpPos = Decimal.toExpPos;
    try {
      Decimal.set({ toExpPos: 2 });
      expect(formatCellValue(exact('100'))).toBe('1e+2');
    } finally {
      Decimal.set({ toExpPos });
    }
  });
  it('keeps the exact distance to logarithm and inverse function boundaries', () => {
    for (const [formula, expected] of [
      ['LOG1P(-1+1E-100)', '≈-230.258509299405'],
      ['ATANH(1-1E-100)', '≈115.475828239982'],
      ['ATANH(-1+1E-100)', '≈-115.475828239982'],
      ['LN(1+1E-100)', '≈1e-100'],
      ['LOG10(1-1E-100)', '≈-4.34294481903252e-101'],
      ['ACOS(1-1E-100)', '≈1.4142135623731e-50'],
      ['ACOSH(1+1E-100)', '≈1.4142135623731e-50'],
    ])
      expect(formatCellValue(calculate('=' + formula), { significantDigits: 15 })).toBe(expected);
    for (const formula of [
      'LOG1P(-1)',
      'ATANH(1)',
      'ASIN(1+1E-100)',
      'ACOS(-1-1E-100)',
      'ACOSH(1-1E-100)',
    ])
      expect(calculate('=' + formula)).toEqual({ kind: 'error', code: '#NUM!' });
  });
  it('isolates arithmetic precision between consumers', () => {
    const a = createArithmetic({ precision: 32 }),
      b = createArithmetic({ precision: 100 });
    expect(a.sqrt(a.parse('2')).numerator.length).toBeLessThan(
      b.sqrt(b.parse('2')).numerator.length,
    );
    expect(a.sqrt(a.parse('2')).precision).toBe(32);
  });
});

describe('SE-CALC-2.1: text order does not follow the runtime locale', () => {
  afterEach(() => vi.restoreAllMocks());
  it('compares text with one fixed collation', () => {
    const localeCompare = vi.spyOn(String.prototype, 'localeCompare');
    expect(calculate('=IF("Äpfel"<"Birnen",1,0)')).toEqual(exact('1'));
    expect(calculate('=IF("a"="A",1,0)')).toEqual(exact('1'));
    expect(localeCompare).not.toHaveBeenCalled();
  });
});

describe('SE-CALC-2.1: workbook formulas', () => {
  it('reads other sheets, named values, ranges, and absolute references', () => {
    const workbook: Workbook = {
      schemaVersion: 1,
      worksheets: [
        { id: 'first', name: 'First sheet', data: [['1E-25'], ['2E-25']] },
        {
          id: 'second',
          name: 'Second',
          data: [["=SUM('First sheet'!$A$1:A2)/3", "=SUM('First sheet'!A:A)", '=rate*2']],
        },
      ],
    };
    const values = calculateWorkbook(
      workbook,
      {},
      { readName: (name) => (name === 'rate' ? createArithmetic().parse('1') : undefined) },
    ).worksheets[1].values[0];
    expect(values[0]).toEqual(exact('1', '10000000000000000000000000'));
    expect(values[1]).toEqual(exact('3', '10000000000000000000000000'));
    expect(values[2]).toEqual(exact('2'));
  });
  it.each(['ISNUMBER', 'ISTEXT', 'ISBLANK', 'ISLOGICAL', 'ISNONTEXT'])(
    'inspects inline and referenced errors with %s',
    (name) => {
      const workbook = createWorkbook([['=1/0', '=' + name + '(NA())', '=' + name + '(A1)']]);
      expect(calculateWorkbook(workbook).worksheets[0].values[0].slice(1)).toEqual([
        name === 'ISNONTEXT',
        name === 'ISNONTEXT',
      ]);
    },
  );
  it('evaluates IF lazily and exposes typed formula errors', () => {
    expect(calculate('=IF(FALSE,1/0,7)')).toEqual(exact('7'));
    expect(calculate('=IFERROR(1/0,9)')).toEqual(exact('9'));
    expect(calculate('=ISERROR(1/0)')).toBe(true);
    expect(calculate('=NoSuchSheet!A1')).toEqual({ kind: 'error', code: '#REF!' });
    expect(calculate('=MISSING(2)')).toEqual({ kind: 'error', code: '#NAME?' });
    expect(calculate('=2+')).toEqual({ kind: 'error', code: '#ERROR!' });
    expect(calculate('=1/0')).toEqual({ kind: 'error', code: '#DIV/0!' });
  });
  it('bounds deeply nested authored formulas and validates coordinate-only references', () => {
    expect(calculate('=' + '('.repeat(400) + '1' + ')'.repeat(400))).toEqual({
      kind: 'error',
      code: '#LIMIT!',
    });
    expect(calculate('=ROW(Missing!A1)')).toEqual({ kind: 'error', code: '#REF!' });
    expect(calculate('=COLUMN(XFE1)')).toEqual({ kind: 'error', code: '#REF!' });
  });
  it('detects cross-sheet cycles and bounds expensive ranges', () => {
    const workbook: Workbook = {
      schemaVersion: 1,
      worksheets: [
        { id: 'a', name: 'A', data: [['=B!A1']] },
        { id: 'b', name: 'B', data: [['=A!A1']] },
      ],
    };
    expect(calculateWorkbook(workbook).worksheets[0].values[0][0]).toEqual({
      kind: 'error',
      code: '#CYCLE!',
    });
    expect(calculate('=SUM(A1:XFD1048576)')).toEqual({ kind: 'error', code: '#LIMIT!' });
    expect(calculate('=1e99999999')).toEqual({ kind: 'error', code: '#LIMIT!' });
  });
  it.each([
    ['=IFERROR(B1,FALLBACK())', '=A1'],
    ['=B1', '=IFERROR(A1,FALLBACK())'],
  ])('publishes a typed error for every evaluated cycle member (%s)', (first, second) => {
    let fallbackCalls = 0;
    const workbook = createWorkbook([[first, second, '=IFERROR(A1,7)', '=IF(FALSE,D1,8)']]);
    const result = calculateWorkbook(
      workbook,
      {},
      {
        callFunction() {
          fallbackCalls++;
          return exact('0');
        },
      },
    );
    const cycle = { kind: 'error', code: '#CYCLE!' };
    expect(result.worksheets[0].values[0]).toEqual([cycle, cycle, exact('7'), exact('8')]);
    expect(fallbackCalls).toBe(0);
  });
  it('supports aggregate, statistical, text, and host-defined functions', () => {
    expect(calculate('=AVERAGE(1,2,3)')).toEqual(exact('2'));
    expect(calculate('=VAR.S(1,2,3)')).toEqual(exact('1'));
    expect(calculate('=STDEV.P(1,1)')).toEqual(exact('0'));
    expect(calculate('=UPPER(LEFT("example",3))&"!"')).toBe('EXA!');
    expect(
      calculateWorkbook(
        createWorkbook([['=DOUBLE(3)']]),
        {},
        {
          callFunction: (name, args) =>
            name === 'DOUBLE' && isNumeric(args[0])
              ? createArithmetic().multiply(args[0], createArithmetic().parse('2'))
              : undefined,
        },
      ).worksheets[0].values[0][0],
    ).toEqual(exact('6'));
  });
});

describe('SE-4: evaluation cost does not depend on reading order', () => {
  it('applies the remaining range budget after a forward formula read resumes', () => {
    const values = Array.from({ length: 25 }, (_, index) => [index === 24 ? '=1' : '1']);
    const above = createWorkbook([['=SUM(A2:A26)'], ...values]);
    const below = createWorkbook([...values, ['=SUM(A1:A25)']]);
    const options = { maxOperations: 60 };
    expect(calculateWorkbook(above, options).worksheets[0].values[0][0]).toEqual(exact('25'));
    expect(calculateWorkbook(below, options).worksheets[0].values[25][0]).toEqual(exact('25'));
  });
  it('sums a range placed above its data about as fast as below it', () => {
    const values = Array.from({ length: 9_999 }, (_, y) => [String(y + 1)]);
    const above = createWorkbook([['=SUM(A2:A10000)'], ...values]),
      below = createWorkbook([...values, ['=SUM(A1:A9999)']]);
    time(below);
    const first = time(below),
      second = time(above);
    expect(second.result.worksheets[0].values[0][0]).toEqual(
      first.result.worksheets[0].values[9_999][0],
    );
    // A forward read once threw an Error per cell: about seven times slower than reading back.
    expect(second.elapsed).toBeLessThan(Math.max(3 * first.elapsed, 50));
    expect(second.elapsed).toBeLessThan(1_000);
  });
});

it('SE-CALC-2.1: canonical inputs and direct host operands share the numeric digit budget', () => {
  const big = {
    kind: 'number' as const,
    numerator: '1'.repeat(33),
    denominator: '1',
    approximate: false,
  };
  const workbook = createWorkbook([['1', '=HOSTVALUE', '=HOSTCALL()', '=A1', '=HOSTVALUE+1']]);
  workbook.worksheets[0].inputValues = { A1: big };
  const result = calculateWorkbook(
    workbook,
    { maxIntegerDigits: 32 },
    { readName: () => big, callFunction: () => big },
  );
  expect(result.worksheets[0].values[0]).toEqual(
    Array.from({ length: 5 }, () => ({ kind: 'error', code: '#LIMIT!' })),
  );
});

describe('SE-CALC-5.1: direct references give their physical dimensions', () => {
  it.each([false, true])('counts the same coordinates with a merge present: %s', (merged) => {
    const workbook = createWorkbook([
      ['=ROWS(A1:C2)', '=COLUMNS(C2:A1)', '=ROWS(B2)', '=COLUMNS(A1)'],
      ['', '=1/0'],
    ]);
    if (merged) workbook.worksheets[0].mergeCells = { A1: [3, 2] };
    const result = calculateWorkbook(workbook);
    expect(result.worksheets[0].values[0].map((v) => formatCellValue(v))).toEqual([
      '2',
      '3',
      '1',
      '1',
    ]);
    expect(
      Object.values(result.dependencies?.cells ?? {}).every((reads) => reads.length === 0),
    ).toBe(true);
  });
  it('checks sheet and grid validity, and counts legal ranges beyond the read budget', () => {
    const workbook = createWorkbook([
      [
        '=ROWS(B1:B1048576)',
        '=COLUMNS(A1:XFD1)',
        '=ROWS(XFE1)',
        '=COLUMNS(Gone!A1)',
        '=ROWS(#REF!)',
      ],
    ]);
    const result = calculateWorkbook(workbook);
    expect(result.worksheets[0].values[0].map((v) => formatCellValue(v))).toEqual([
      '1048576',
      '16384',
      '#REF!',
      '#REF!',
      '#REF!',
    ]);
    expect(
      Object.values(result.dependencies?.cells ?? {}).every((reads) => reads.length === 0),
    ).toBe(true);
  });
  it('keeps empty-sheet and merge extents plus the normal expression depth limit', () => {
    const workbook = createWorkbook([['=ROWS(Blank!A:A)', '=COLUMNS(Blank!1:1)']]);
    workbook.worksheets.push({ id: 'empty', name: 'Blank', data: [] });
    const shown = () =>
      calculateWorkbook(workbook).worksheets[0].values[0].map((v) => formatCellValue(v));
    expect(shown()).toEqual(['1', '1']);
    workbook.worksheets[1].mergeCells = { C4: [3, 2] };
    expect(shown()).toEqual(['5', '5']);
    expect(calculateWorkbook(workbook, { maxDepth: 1 }).worksheets[0].values[0][0]).toMatchObject({
      code: '#LIMIT!',
    });
  });
  it('keeps extent dependencies for whole lines and evaluates computed arguments normally', () => {
    const workbook = createWorkbook([
      ['=ROWS(A:A)', '=COLUMNS(1:1)', '=ROWS(INDEX(B2:C3,0,1))', '=ROWS(MISSING())'],
      ['', '2', '3'],
      ['', '4', '5'],
    ]);
    const callFunction = vi.fn();
    const result = calculateWorkbook(workbook, {}, { callFunction });
    expect(result.worksheets[0].values[0].map((v) => formatCellValue(v))).toEqual([
      '3',
      '4',
      '2',
      '#NAME?',
    ]);
    expect(result.dependencies?.extents).toEqual({
      '["sheet-1",0,0]': ['sheet-1'],
      '["sheet-1",1,0]': ['sheet-1'],
    });
    expect(result.dependencies?.cells['["sheet-1",2,0]']).toHaveLength(4);
    expect(callFunction).toHaveBeenCalledOnce();
  });
});
