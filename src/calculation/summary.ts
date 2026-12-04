import type { NumericOptions } from './rational.js';
import { createQuantityArithmetic } from './units.js';
import { CalculationError, type CellValue, isNumeric, type NumericValue } from './values.js';

/** A statistic, or null when its calculation has no defined result. */
const available = (calculate: () => NumericValue) => {
  try {
    return calculate();
  } catch (error) {
    if (!(error instanceof CalculationError)) throw error;
    return null;
  }
};

/** The count of non-empty cells and the exact sum and average of the numeric ones. */
export interface SelectionSummary {
  count: number;
  sum: NumericValue | null;
  average: NumericValue | null;
}

/** Selection statistics use the same physical-kind and exact-value rules as formulas. */
export function summarizeCellValues(
  values: readonly CellValue[],
  options: NumericOptions = {},
): SelectionSummary {
  const numeric = values.filter(isNumeric),
    arithmetic = createQuantityArithmetic(options);
  return {
    count: values.filter((value) => value !== null && value !== '').length,
    sum: available(() => numeric.reduce(arithmetic.add, arithmetic.parse('0'))),
    average: numeric.length ? available(() => arithmetic.average(numeric)) : null,
  };
}
