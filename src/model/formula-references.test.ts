import { describe, expect, it } from 'vitest';
import { parseFormula } from './formula-parser.js';
import { parseFormulaReferenceHighlights } from './formula-reference-parser.js';
import {
  moveAddress,
  moveRange,
  rewriteStructureReferences,
  translateFormulaReferences,
} from './formula-references.js';
import {
  formatSpreadsheetColumnName,
  parseSpreadsheetColumnName,
} from './spreadsheet-addressing.js';
import { renameWorksheet, type StructureChange } from './structure.js';
import { createWorkbook } from './workbook.js';

describe('SE-CHROME-2.1, SE-CALC-2.1: formula reference tokens', () => {
  it('preserves sheet qualification, whitespace, absolute axes and host bindings when moving references', () => {
    const formula = "='Other sheet'! $A$1 : A3 + {{A1}} + A2";
    const insert = { axis: 'row', kind: 'insert', index: 1, count: 1 } as const;
    expect(
      rewriteStructureReferences(formula, insert, { currentSheet: 'Here', targetSheet: 'Here' }),
    ).toBe("='Other sheet'! $A$1 : A3 + {{A1}} + A3");
    expect(
      rewriteStructureReferences(formula, insert, {
        currentSheet: 'Here',
        targetSheet: 'Other sheet',
      }),
    ).toBe("='Other sheet'! $A$1 : A4 + {{A1}} + A2");
    expect(translateFormulaReferences(formula, 2, 3)).toBe(
      "='Other sheet'! $A$1 : C6 + {{A1}} + C5",
    );
  });

  it.each(["'", '"'])(
    'recognizes %s as a numeric angle unit before later cell references',
    (unit) => {
      const expression = `1${unit} + A1 + 'Other sheet'!B2`;
      expect(parseFormula(expression)).toMatchObject({
        left: { left: { kind: 'quantity', unit }, right: { kind: 'reference' } },
      });
      expect(
        parseFormulaReferenceHighlights('=' + expression).map((token) => token.originalText),
      ).toEqual(['A1']);
      expect(translateFormulaReferences('=' + expression, 1, 1)).toBe(
        `=1${unit} + B2 + 'Other sheet'!C3`,
      );
      const workbook = createWorkbook([['=' + expression]]);
      workbook.worksheets.push({ id: 'other', name: 'Other sheet', data: [['2']] });
      expect(renameWorksheet(workbook, 'other', 'Inputs').worksheets[0].data[0][0]).toBe(
        `=1${unit} + A1 + 'Inputs'!B2`,
      );
    },
  );

  it('parses remainder before an operand and percent before an additive operator', () => {
    for (const operand of ['{{rate}}', 'Été!A1', '𐐀!A1', '#DIV/0!']) {
      expect(parseFormula('11 % ' + operand)).toMatchObject({ kind: 'binary', operator: '%' });
    }
    expect(parseFormula('25% + 1')).toMatchObject({
      kind: 'binary',
      operator: '+',
      left: { kind: 'unary', operator: '%' },
    });
  });

  it('renames a qualified reference without changing the spacing after its qualifier', () => {
    const workbook = createWorkbook([["='Other sheet'! \t$A$1 : A3"]]);
    workbook.worksheets.push({ id: 'other', name: 'Other sheet', data: [['1']] });
    expect(renameWorksheet(workbook, 'other', 'Data').worksheets[0].data[0][0]).toBe(
      "='Data'! \t$A$1 : A3",
    );
  });

  it('finds range endpoints consistently in drafts and calculation', () => {
    const text = 'SUM(B2 : $A$1, "C3", {{D4}}, LOG10 (10), Other! E5, A7';
    expect(
      parseFormulaReferenceHighlights('=' + text).map((reference) => reference.originalText),
    ).toEqual(['B2 : $A$1', 'A7']);
    expect(parseFormula(text + ')')).toMatchObject({
      kind: 'call',
      args: [
        { kind: 'reference', start: { x: 1, y: 1 }, end: { x: 0, y: 0 } },
        { kind: 'literal', value: 'C3' },
        { kind: 'name', name: 'D4' },
        { kind: 'call', name: 'LOG10' },
        { kind: 'reference', sheetName: 'Other' },
        { kind: 'reference' },
      ],
    });
  });

  it('rejects addresses beyond the grid without formatting overflowing column indices', () => {
    const longColumn = 'A'.repeat(300);
    expect(parseSpreadsheetColumnName(longColumn)).toBeNull();
    expect(formatSpreadsheetColumnName(Infinity)).toBe('A');
    expect(parseFormula(longColumn + '1')).toEqual({ kind: 'error', code: '#REF!' });
    expect(
      parseFormulaReferenceHighlights('=' + longColumn + '1 + A1').map(
        (reference) => reference.originalText,
      ),
    ).toEqual(['A1']);
    expect(translateFormulaReferences('=XFD1', 1, 0)).toBe('=#REF!');
  });
});

it('SE-HOST-MODEL-2.1: a column edit leaves a formula with no moved coordinates byte-for-byte unchanged', () => {
  const formula = '=SUM(a1,$b:$c,a3:$D4)';
  const sheets = { currentSheet: 'Data', targetSheet: 'Data' };
  const insert = { axis: 'column' as const, kind: 'insert' as const, index: 5, count: 1 };
  expect(rewriteStructureReferences(formula, insert, sheets)).toBe(formula);
});

const rows = (kind: 'insert' | 'delete', index: number, count = 1): StructureChange => ({
  axis: 'row',
  kind,
  index,
  count,
});
const columns = (kind: 'insert' | 'delete', index: number, count = 1): StructureChange => ({
  axis: 'column',
  kind,
  index,
  count,
});

describe('SE-CALC-2.1, SE-HOST-MODEL-2.1: reference rewriting at the edges of the grid', () => {
  const here = { currentSheet: 'Here', targetSheet: 'Here' };
  it('keeps a range written bottom-up in its authored order when rows move', () => {
    expect(rewriteStructureReferences('=B3:B1', rows('insert', 1), here)).toBe('=B4:B1');
  });

  it('shrinks a range whose first rows are deleted and leaves ranges before the deletion alone', () => {
    expect(rewriteStructureReferences('=A3:A5', rows('delete', 1, 2), here)).toBe('=A2:A3');
    expect(rewriteStructureReferences('=SUM(A1:A2)+A9', rows('delete', 3), here)).toBe(
      '=SUM(A1:A2)+A8',
    );
  });

  it('turns a reference pushed past the last row or column into #REF! and keeps one landing on it', () => {
    expect(rewriteStructureReferences('=A1048576', rows('insert', 0), here)).toBe('=#REF!');
    expect(rewriteStructureReferences('=A1048575', rows('insert', 0), here)).toBe('=A1048576');
    expect(rewriteStructureReferences('=XFD:XFD', columns('insert', 0), here)).toBe('=#REF!');
    expect(rewriteStructureReferences('=1048576:1048576', rows('insert', 0), here)).toBe('=#REF!');
    expect(rewriteStructureReferences('=1048575:1048575', rows('insert', 0), here)).toBe(
      '=1048576:1048576',
    );
    // One end leaving the grid is enough.
    expect(rewriteStructureReferences('=A1048575:A1048576', rows('insert', 0), here)).toBe(
      '=#REF!',
    );
    expect(rewriteStructureReferences('=XFC:XFD', columns('insert', 0), here)).toBe('=#REF!');
  });

  it('moves whole columns only for column edits and whole rows only for row edits, keeping anchors', () => {
    expect(rewriteStructureReferences('=$B:$C+AB:AC', columns('insert', 0), here)).toBe(
      '=$C:$D+AC:AD',
    );
    expect(rewriteStructureReferences('=B:C+A5', rows('insert', 0), here)).toBe('=B:C+A6');
    expect(rewriteStructureReferences('=AB12', rows('insert', 0), here)).toBe('=AB13');
    expect(rewriteStructureReferences('=2:3+E1', columns('insert', 0), here)).toBe('=2:3+F1');
  });

  it('replaces a deleted qualified reference by #REF! without its sheet name', () => {
    expect(rewriteStructureReferences('=Here!A2+Here!A5', rows('delete', 1), here)).toBe(
      '=#REF!+Here!A4',
    );
  });

  it('moves single addresses and ranges, and rejects text that is not one', () => {
    expect(moveAddress('B2', columns('insert', 0, 2))).toBe('D2');
    expect(moveAddress('not an address', rows('insert', 0))).toBeNull();
    expect(moveRange('B2:C4', rows('insert', 0))).toBe('B3:C5');
    expect(moveRange('B2:C4', columns('insert', 0))).toBe('C2:D4');
    expect(moveRange('B2:C2', rows('delete', 1))).toBeNull();
    expect(moveRange('not a range', rows('insert', 0))).toBeNull();
  });

  it('translates only formulas, after leading spaces, and leaves unknown addresses as written', () => {
    expect(translateFormulaReferences('A1', 1, 1)).toBe('A1');
    expect(translateFormulaReferences('  =A1', 1, 1)).toBe('  =B2');
    expect(translateFormulaReferences('=XFE1+A1', 1, 1)).toBe('=XFE1+B2');
  });

  it('keeps the spelling of an axis that does not move and shifts multi-letter, multi-digit cells', () => {
    expect(translateFormulaReferences('=a1', 0, 1)).toBe('=a2');
    expect(translateFormulaReferences('=AB12', 1, 1)).toBe('=AC13');
    expect(translateFormulaReferences('=$A$1:B$2', 1, 1)).toBe('=$A$1:C$2');
    expect(translateFormulaReferences('=1:2', 0, 1)).toBe('=2:3');
    expect(translateFormulaReferences('=A:B', 1, 0)).toBe('=B:C');
  });

  it('copies a reference onto the last row but turns one leaving the grid, or either end of a range, into #REF!', () => {
    expect(translateFormulaReferences('=A1', 0, 1048575)).toBe('=A1048576');
    expect(translateFormulaReferences('=A1', 0, -1)).toBe('=#REF!');
    expect(translateFormulaReferences('=A1:A2', 0, 1048575)).toBe('=#REF!');
    expect(translateFormulaReferences('=A1:A2', 0, -1)).toBe('=#REF!');
  });
});
