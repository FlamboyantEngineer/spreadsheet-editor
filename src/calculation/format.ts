import { Decimal } from 'decimal.js';
import { isBoolean } from '../model/decoding.js';
import { dimensionLabel } from './units.js';
import { type CellValue, isError, isNumeric, type NumericValue } from './values.js';

export interface DisplayOptions {
  significantDigits?: number;
  notation?: 'auto' | 'decimal' | 'fraction';
  approximationMarker?: boolean;
}

function plainText(value: Exclude<CellValue, NumericValue>): string {
  if (isError(value)) return value.code;
  if (value === null || value === undefined) return '';
  if (isBoolean(value)) return value ? 'TRUE' : 'FALSE';
  return value;
}

const defaultDisplayDigits = 32;
const displayDecimal = (precision: number) =>
  Decimal.clone({ precision, rounding: Decimal.ROUND_HALF_EVEN });
const defaultDisplayDecimal = displayDecimal(defaultDisplayDigits);

/** Decimal clones inherit the caller's exponent range and notation thresholds. */
function canReuseDefault(digits: number): boolean {
  return (
    digits === defaultDisplayDigits &&
    defaultDisplayDecimal.minE === Decimal.minE &&
    defaultDisplayDecimal.maxE === Decimal.maxE &&
    defaultDisplayDecimal.toExpNeg === Decimal.toExpNeg &&
    defaultDisplayDecimal.toExpPos === Decimal.toExpPos
  );
}

function numberText(value: NumericValue, options: DisplayOptions): string {
  const digits = options.significantDigits ?? defaultDisplayDigits;
  if (!Number.isInteger(digits) || digits < 1 || digits > 10_000)
    throw new RangeError('Invalid display precision.');
  if (options.notation === 'fraction')
    return value.denominator === '1' ? value.numerator : `${value.numerator}/${value.denominator}`;
  const D = canReuseDefault(digits) ? defaultDisplayDecimal : displayDecimal(digits);
  const number = new D(value.numerator).div(value.denominator);
  return options.notation === 'decimal' ? number.toFixed() : number.toString();
}

export function formatCellValue(value: CellValue, options: DisplayOptions = {}): string {
  if (!isNumeric(value)) return plainText(value);
  const text = numberText(value, options);
  const rendered = value.approximate && options.approximationMarker !== false ? `≈${text}` : text;
  const unit = dimensionLabel(value);
  return unit ? `${rendered} ${unit}` : rendered;
}
