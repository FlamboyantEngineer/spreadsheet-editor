// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { createWorkbook } from '../model/workbook.js';
import type { JSpreadsheetWorksheetInstance } from './jspreadsheet-types.js';
import { nativeFillChanges } from './native-fill.js';
import { captureWorksheetCellChanges } from './worksheet-data.js';

function drag(source: [number, number, number, number], x: number, y: number) {
  const first = document.createElement('td');
  first.dataset.x = String(x);
  first.dataset.y = String(y);
  return { selectedContainer: source, selection: [first] } satisfies JSpreadsheetWorksheetInstance;
}

describe('SE-UI-1.1 native fill', () => {
  it('repeats the source block and offsets references from their own source cells', () => {
    const sheet = createWorkbook([
      [null, true, '=B1'],
      [null, false, '=B2'],
    ]).worksheets[0];
    const changes = [0, 1].flatMap((y) =>
      [3, 4, 5, 6].map((x) => ({ x, y, value: 'vendor value' })),
    );
    const filled = nativeFillChanges(drag([1, 0, 2, 1], 3, 0), sheet, changes);
    expect(filled.map((cell) => cell.value)).toEqual([
      true,
      '=D1',
      true,
      '=F1',
      false,
      '=D2',
      false,
      '=F2',
    ]);
  });

  it('fills above a canonical seed with its complete override and preserves an equal destination', () => {
    const sheet = createWorkbook([['1'], ['1'], ['1']]).worksheets[0];
    const canonical = {
      kind: 'number' as const,
      numerator: '19',
      denominator: '7',
      approximate: true,
      precision: 18,
      provenance: { instrument: 'scale' },
    };
    sheet.inputValues = { A2: structuredClone(canonical), A3: canonical };
    const engine = drag([0, 2, 0, 2], 0, 0);
    const filled = nativeFillChanges(engine, sheet, [
      { x: 0, y: 0, value: -1 },
      { x: 0, y: 1, value: 0 },
    ]);
    const next = captureWorksheetCellChanges(sheet, filled);
    expect(next.inputValues?.A1).toEqual(canonical);
    expect(next.inputValues?.A2).toBe(sheet.inputValues.A2);
    expect(next.data).toEqual(sheet.data);
    expect(captureWorksheetCellChanges(next, filled)).toBe(next);
  });

  it('retains native numeric series in both directions without rounding long decimal inputs', () => {
    const engine = drag([0, 2, 0, 2], 0, 0);
    const changes = [{ x: 0, y: 0, value: 0 }];
    const filled = (input: string | number) =>
      nativeFillChanges(engine, createWorkbook([[], [], [input]]).worksheets[0], changes)[0].value;
    expect(filled(2)).toBe(0);
    expect(filled(0)).toBe(0);
    expect(filled('0')).toBe('-2');
    expect(filled('0.000000000000000000001')).toBe('-1.999999999999999999999');
  });
});
