import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { isObject, isString } from '../model/decoding.js';
import { createWorkbook } from '../model/workbook.js';
import { calculateWorkbook, SUPPORTED_FUNCTIONS } from './evaluator.js';
import { formatCellValue } from './format.js';

const evaluate = (formula: string) =>
  calculateWorkbook(createWorkbook([[formula]])).worksheets[0].values[0][0];
describe('SE-CALC-5.1: enabled function catalog', () => {
  it('covers every supported worksheet name and alias at the reviewed commit', () => {
    const catalog: unknown = JSON.parse(
      readFileSync(new URL('../../specs/FUNCTION-CATALOG.json', import.meta.url), 'utf8'),
    );
    const listed =
      isObject(catalog) && 'worksheetFunctions' in catalog ? catalog.worksheetFunctions : null;
    const worksheetFunctions = Array.isArray(listed) ? listed.filter(isString) : [];
    expect(worksheetFunctions.length).toBeGreaterThan(100);
    expect(worksheetFunctions.filter((name) => !SUPPORTED_FUNCTIONS.includes(name))).toEqual([]);
    expect(SUPPORTED_FUNCTIONS.includes('ACCRINT')).toBe(false);
    expect(evaluate('=ACCRINT(1,2,3)')).toMatchObject({ code: '#NAME?' });
  });
  it.each([
    ['=COUNTIF(A2:A4,">1")', '2'],
    ['=SUMIF(A2:A4,">1",B2:B4)', '50'],
    ['=SUMIFS(B2:B4,A2:A4,">1",A2:A4,"<3")', '20'],
    ['=AVERAGEIF(A2:A4,">1",B2:B4)', '25'],
    ['=MAXIFS(B2:B4,A2:A4,"<=2")', '20'],
    ['=SUMPRODUCT(A2:A4,B2:B4)', '140'],
    ['=MEDIAN(A2:A4)', '2'],
    ['=LARGE(B2:B4,2)', '20'],
    ['=RANK.AVG(2,A2:A4)', '2'],
    ['=INDEX(B2:B4,2)', '20'],
    ['=MATCH(2,A2:A4,0)', '2'],
    ['=VLOOKUP(2,A2:B4,2,FALSE)', '20'],
    ['=LOOKUP(2.5,A2:A4,B2:B4)', '20'],
  ])('evaluates %s against ranges and typed values', (formula, expected) => {
    const result = calculateWorkbook(
      createWorkbook([[formula], ['1', '10'], ['2', '20'], ['3', '30']]),
    );
    expect(formatCellValue(result.worksheets[0].values[0][0])).toBe(expected);
  });
  it.each([
    ['=SWITCH(2,1,1/0,2,7,0)', '7'],
    ['=CEILING.MATH(-2.4)', '-2'],
    ['=CEILING.PRECISE(2.4,)', '0'],
    ['=FLOOR.MATH(-2.4,1,1)', '-2'],
    ['=MROUND(7,2)', '8'],
    ['=EVEN(3)', '4'],
    ['=ODD(-2)', '-3'],
    ['=CONVERT(1,"in","mm")', '25.4'],
    ['=PROPER("hELLO WORLD")', 'Hello World'],
    ['=SUBSTITUTE("a-a-a","a","b",2)', 'a-b-a'],
    ['=REPLACE("abc",2,1,"Z")', 'aZc'],
    ['=SEARCH("b?","aBcde")', '2'],
    ['=TEXTJOIN("-",TRUE,"a","","b")', 'a-b'],
    ['=UNICODE("é")', '233'],
    ['=AVG(1,2,3)', '2'],
    ['=TEXT(0.125,"0.0%")', '12.5%'],
  ])('evaluates %s', (formula, expected) => {
    expect(formatCellValue(evaluate(formula))).toBe(expected);
  });
  it.each([
    ['LOOKUP(2,A2:B4)', '20'],
    ['LOOKUP(2,A2:B3)', '20'],
    ['LOOKUP(2,TRANSPOSE(A2:B4))', '20'],
    ['LOOKUP(2,A2:A4,B2:B4)', '20'],
    ['LOOKUP(3,A2:A4,B2:B4)', '0'],
    ['LOOKUP("zzz",A2:A4)', '#N/A'],
    ['MATCH(2,A2:B4,0)', '#N/A'],
    ['VLOOKUP(2,A2:B4,2.9,FALSE)', '20'],
    ['HLOOKUP(2,TRANSPOSE(A2:B4),2.9,FALSE)', '20'],
    ['VLOOKUP(2,A2:B4,0,FALSE)', '#VALUE!'],
    ['HLOOKUP(2,TRANSPOSE(A2:B4),1048577,FALSE)', '#REF!'],
  ])('selects the lookup axis and resolves the return position for %s', (formula, expected) => {
    const workbook = createWorkbook([['=' + formula], ['1', '10'], ['2', '20'], ['3', null]]);
    expect(formatCellValue(calculateWorkbook(workbook).worksheets[0].values[0][0])).toBe(expected);
  });
  it('ignores errors in LOOKUP keys and preserves a matched output error', () => {
    const workbook = createWorkbook([
      ['=LOOKUP(2,A2:B4)', '=LOOKUP(3,A2:B4)'],
      ['1', 'first'],
      ['=NA()', 'unused'],
      ['3', '=1/0'],
    ]);
    expect(calculateWorkbook(workbook).worksheets[0].values[0]).toEqual([
      'first',
      { kind: 'error', code: '#DIV/0!' },
    ]);
  });
  it.each([
    'COUNTIFS(A2:C2,">0",A2:A4,">0")',
    'SUMIFS(A2:C2,A2:A4,">0")',
    'AVERAGEIFS(A2:C2,A2:A4,">0")',
    'MAXIFS(A2:C2,A2:A4,">0")',
    'MINIFS(A2:C2,A2:A4,">0")',
    'SUMPRODUCT(A2:C2,A2:A4)',
  ])('rejects ranges with different row and column counts for %s', (formula) => {
    const workbook = createWorkbook([['=' + formula], ['1', '2', '3'], ['2'], ['3']]);
    expect(calculateWorkbook(workbook).worksheets[0].values[0][0]).toMatchObject({
      code: '#VALUE!',
    });
  });
  it('matches ordered numeric criteria only against numbers in mixed cell ranges', () => {
    const workbook = createWorkbook([
      ['=COUNTIF(A2:A8,">0")', '=COUNTIF(A2:A8,"<2")', '=SUMIF(A2:A8,">0",B2:B8)'],
      ['1', '5'],
      [true, '10'],
      ['words', '20'],
      ["'2", '40'],
      [null, '80'],
      ['=NA()', '160'],
      ['-1', '320'],
    ]);
    expect(
      calculateWorkbook(workbook).worksheets[0].values[0].map((value) => formatCellValue(value)),
    ).toEqual(['1', '2', '5']);
  });
  it.each(['AND', 'OR', 'XOR'])(
    'ignores text and blanks in %s references and propagates a later error',
    (name) => {
      const workbook = createWorkbook([
        [
          '=' + name + '(A2:A4)',
          '=' + name + '(A3:A4)',
          '=' + name + '(A2:A5)',
          '=' + name + '(A3,TRUE)',
        ],
        [true],
        ['text'],
        [null],
        ['=1/0'],
      ]);
      expect(calculateWorkbook(workbook).worksheets[0].values[0]).toEqual([
        true,
        { kind: 'error', code: '#VALUE!' },
        { kind: 'error', code: '#DIV/0!' },
        true,
      ]);
    },
  );
  it('propagates the numeric limit when parsing a relational criterion', () => {
    const workbook = createWorkbook([['=COUNTIF(A2:A3,">1E32")'], ['1'], ['2']]);
    expect(
      calculateWorkbook(workbook, { maxIntegerDigits: 32 }).worksheets[0].values[0][0],
    ).toMatchObject({ code: '#LIMIT!' });
  });
  it.each(['FLOOR', 'CEILING'])(
    'rejects negative significance for a positive number in %s',
    (name) => {
      expect(evaluate('=' + name + '(2.5,-2)')).toMatchObject({ code: '#NUM!' });
      expect(formatCellValue(evaluate('=' + name + '(-2.5,-2)'))).toBe(
        name === 'FLOOR' ? '-2' : '-4',
      );
    },
  );
  it('preserves tiny nonzero inputs in approximate expm1 and log1p', () => {
    for (const formula of ['=EXPM1(1E-1000)', '=LOG1P(1E-1000)']) {
      const value = evaluate(formula);
      expect(value).toMatchObject({ kind: 'number', approximate: true });
      expect(formatCellValue(value)).toBe('≈1e-1000');
    }
  });
});
