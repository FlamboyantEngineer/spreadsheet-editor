import { describe, expect, it } from 'vitest';
import { parseFormula } from './formula-parser.js';
import { parseFormulaReferenceHighlights } from './formula-reference-parser.js';
import { rewriteStructureReferences, translateFormulaReferences } from './formula-references.js';
import {
  formatSpreadsheetColumnName,
  parseSpreadsheetColumnName,
} from './spreadsheet-addressing.js';
import { renameWorksheet } from './structure.js';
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
