import { describe, expect, it } from 'vitest';
import { createSpreadsheetCopy, pasteSpreadsheetCopy } from './clipboard.js';
import { translateFormulaReferences } from './formula-references.js';
import { createWorkbook } from './workbook.js';

describe('SE-HOST-MODEL-3.1: authored clipboard references', () => {
  it('shifts relative axes and leaves quoted text, absolute axes and scientific numbers intact', () => {
    expect(translateFormulaReferences('=SUM(A1:B3)+$C4+D$5+$E$6+1E-25+"A1"', 2, 3)).toBe(
      '=SUM(C4:D6)+$C7+F$5+$E$6+1E-25+"A1"',
    );
    expect(translateFormulaReferences("='Other sheet'!A1+B:B+2:4", 1, 2)).toBe(
      "='Other sheet'!B3+C:C+4:6",
    );
    expect(translateFormulaReferences('=A1+$B$2', -1, -1)).toBe('=#REF!+$B$2');
  });
  it('copies formulas relative to their original target and cuts without translation', () => {
    const workbook = createWorkbook([['1', '=A1*2']]);
    const selection = { x1: 1, x2: 1, y1: 0, y2: 0 };
    const copy = createSpreadsheetCopy(
      workbook,
      { sheetId: 'sheet-1', range: selection },
      { text: '2' },
    );
    expect(
      pasteSpreadsheetCopy(workbook, copy, { sheetId: 'sheet-1', x: 2, y: 1 }).worksheets[0]
        .data[1][2],
    ).toBe('=B2*2');
    const cut = createSpreadsheetCopy(
      workbook,
      { sheetId: 'sheet-1', range: selection },
      { text: '2', cut: true },
    );
    expect(
      pasteSpreadsheetCopy(workbook, cut, { sheetId: 'sheet-1', x: 2, y: 1 }).worksheets[0]
        .data[1][2],
    ).toBe('=A1*2');
    expect(workbook.worksheets[0].data).toEqual([['1', '=A1*2']]);
  });
  it('SE-HOST-MODEL-3.1: uses the host factory when pasted data extends tracked lines', () => {
    const workbook = createWorkbook([['1']]);
    workbook.worksheets[0].rowIds = ['row-1'];
    workbook.worksheets[0].columnIds = ['column-1'];
    const copy = createSpreadsheetCopy(
      workbook,
      { sheetId: 'sheet-1', range: { x1: 0, x2: 0, y1: 0, y2: 0 } },
      { text: '1' },
    );
    const next = pasteSpreadsheetCopy(workbook, copy, {
      sheetId: 'sheet-1',
      x: 1,
      y: 1,
      idFactory: (kind) => `host-${kind}`,
    });
    expect(next.worksheets[0].rowIds).toEqual(['row-1', 'host-row']);
    expect(next.worksheets[0].columnIds).toEqual(['column-1', 'host-column']);
  });
  it.each([true, false])(
    'moves an unchanged cut after metadata keys are reordered (identified %s)',
    (identified) => {
      const workbook = createWorkbook([['10', null]]);
      const sheet = workbook.worksheets[0];
      sheet.formats = { A1: { kind: 'number', decimals: 2 } };
      if (identified) {
        sheet.rowIds = ['r1'];
        sheet.columnIds = ['c1', 'c2'];
      }
      const placement = { sheetId: sheet.id, x: 1, y: 0 };
      const cut = createSpreadsheetCopy(
        workbook,
        { sheetId: sheet.id, range: { x1: 0, y1: 0, x2: 0, y2: 0 } },
        { text: '10.00', cut: true },
      );
      sheet.formats.A1 = { decimals: 2, kind: 'number' };
      const moved = pasteSpreadsheetCopy(workbook, cut, placement).worksheets[0];
      expect(moved.data).toEqual([[null, '10']]);
      expect(moved.formats).toEqual({ B1: { decimals: 2, kind: 'number' } });
      sheet.formats.A1.decimals = 3;
      expect(() => pasteSpreadsheetCopy(workbook, cut, placement)).toThrow('changed');
    },
  );
  it('rejects a cut if the source line moved even when its replacement has the same value', () => {
    const workbook = createWorkbook([['same'], ['same']]);
    workbook.worksheets[0].rowIds = ['first-row', 'second-row'];
    workbook.worksheets[0].columnIds = ['first-column'];
    const cut = createSpreadsheetCopy(
      workbook,
      { sheetId: 'sheet-1', range: { x1: 0, y1: 0, x2: 0, y2: 0 } },
      { text: 'same', cut: true },
    );
    const reordered = structuredClone(workbook);
    reordered.worksheets[0].rowIds?.reverse();
    expect(() => pasteSpreadsheetCopy(reordered, cut, { sheetId: 'sheet-1', x: 1, y: 0 })).toThrow(
      'cut source row or column moved',
    );
    expect(reordered.worksheets[0].data).toEqual([['same'], ['same']]);
  });
  it('rejects a cut when an identical row is inserted into a worksheet without row identities', () => {
    const workbook = createWorkbook([['same'], ['other']]);
    const cut = createSpreadsheetCopy(
      workbook,
      { sheetId: 'sheet-1', range: { x1: 0, y1: 0, x2: 0, y2: 0 } },
      { text: 'same', cut: true },
    );
    const inserted = structuredClone(workbook);
    inserted.worksheets[0].data.unshift(['same']);
    expect(() => pasteSpreadsheetCopy(inserted, cut, { sheetId: 'sheet-1', x: 1, y: 0 })).toThrow(
      'cut source worksheet changed',
    );
    expect(inserted.worksheets[0].data).toEqual([['same'], ['same'], ['other']]);
  });
});

it('SE-HOST-MODEL-3.1: pastes a tall host-supplied block within the workbook cell budget', () => {
  const cells = Array.from({ length: 140_000 }, (_, index) => [index]);
  const sheetId = 'sheet-1';
  const selection = { x1: 0, x2: 0, y1: 0, y2: cells.length - 1 };
  const sheet = pasteSpreadsheetCopy(
    createWorkbook(),
    { cells, sheetId, selection, text: '', cut: false },
    { sheetId, x: 0, y: 0 },
  ).worksheets[0];
  expect(sheet.data).toHaveLength(cells.length);
  expect(sheet.data[0]).toEqual([0]);
  expect(sheet.data.at(-1)).toEqual([cells.length - 1]);
});
