import { Decimal } from 'decimal.js';
import { isFormula, isNumericInputText } from '../calculation/cell-evaluation.js';
import { createArithmetic } from '../calculation/rational.js';
import { isNumber, isString } from '../model/decoding.js';
import { translateFormulaReferences } from '../model/formula-references.js';
import { formatSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import type { CellInput, Worksheet } from '../model/workbook.js';
import type { JSpreadsheetWorksheetInstance } from './jspreadsheet-types.js';
import type { GridCellChange } from './worksheet-data.js';

const arithmetic = createArithmetic();
const doubleClicks = new WeakMap<JSpreadsheetWorksheetInstance, WeakRef<Event>>();

/** A double-click fills the rows below. CE assumes a destination row exists. */
export function startDoubleClickFill(engine: JSpreadsheetWorksheetInstance, event: Event): boolean {
  if (event.target !== engine.corner || !engine.selectedContainer) return false;
  if (engine.selectedContainer[3] + 1 >= (engine.records?.length ?? 0)) {
    event.preventDefault();
    event.stopPropagation();
  } else doubleClicks.set(engine, new WeakRef(event));
  return true;
}

/** Retain the native single-row numeric series, with exact arithmetic on authored literals. */
function filledValue(
  source: CellInput,
  { dx, dy }: { dx: number; dy: number },
  seriesValue: CellInput | undefined,
): CellInput {
  if (isFormula(source)) return translateFormulaReferences(source, dx, dy);
  if (seriesValue === undefined || !dy || !source) return source;
  if (!isNumber(source) && !(isString(source) && isNumericInputText(source))) return source;
  const result = arithmetic.add(
    arithmetic.parse(String(source).trim()),
    arithmetic.parse(String(dy)),
  );
  if (
    isNumber(seriesValue) &&
    Number.isFinite(seriesValue) &&
    arithmetic.compare(result, arithmetic.parse(String(seriesValue))) === 0
  )
    return seriesValue;
  // A denominator of d decimal digits contains fewer than 4d factors of two or five.
  // This many significant digits therefore covers every digit of the terminating result.
  const D = Decimal.clone({ precision: result.numerator.length + 4 * result.denominator.length });
  return new D(result.numerator).div(result.denominator).toString();
}

/** Rebuild a native fill's authored destinations from its source, before workbook preflight. */
export function nativeFillChanges(
  engine: JSpreadsheetWorksheetInstance,
  sheet: Worksheet,
  changes: readonly GridCellChange[],
): readonly GridCellChange[] {
  const source = engine.selectedContainer;
  const first = engine.selection?.[0];
  const doubleClick = doubleClicks.get(engine)?.deref();
  if (!source || (!first && !doubleClick?.eventPhase)) return changes;
  const [left, top, right, bottom] = source;
  // CE enumerates fill targets from their top-left in every drag direction.
  const startX = first ? Number(first.dataset.x) : left;
  const startY = first ? Number(first.dataset.y) : bottom + 1;
  return changes.map((change) => {
    const x = left + ((Number(change.x) - startX) % (right - left + 1));
    const y = top + ((Number(change.y) - startY) % (bottom - top + 1));
    const value = sheet.data[y]?.[x] ?? null;
    const dy = Number(change.y) - y;
    const canonical = sheet.inputValues?.[formatSpreadsheetAddress(x, y)];
    const series = top === bottom && startX === left;
    return {
      ...change,
      value: canonical
        ? value
        : filledValue(value, { dx: Number(change.x) - x, dy }, series ? change.value : undefined),
      inputValue: canonical,
    };
  });
}
