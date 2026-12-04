import { isBoolean, isNumber, isObject, isString } from '../model/decoding.js';
import type { Writable } from '../model/writable.js';
import { integerDigitCount } from './integer-digits.js';
import type { Dimension } from './quantity-core.js';
/**
 * Text order for calculation: one fixed collation, so a client and a server compare and sort text the
 * same way whatever their runtime locale.
 */
export const TEXT_COLLATOR = new Intl.Collator('en-US');

export interface NumericValue {
  readonly dimension?: Dimension;
  readonly quantityKind?: string;
  readonly temperature?: 'absolute' | 'difference';
  readonly provenance?: Record<string, string>;
  readonly kind: 'number';
  readonly numerator: string;
  readonly denominator: string;
  readonly approximate: boolean;
  /** Working significant digits for an approximation; absent for exact values. */
  readonly precision?: number;
}

/** Every error a calculated cell can hold. */
export const FORMULA_ERROR_CODES = Object.freeze([
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#ERROR!',
  '#LIMIT!',
  '#CYCLE!',
] as const);
export type FormulaErrorCode = (typeof FORMULA_ERROR_CODES)[number];
export interface ErrorValue {
  readonly kind: 'error';
  readonly code: FormulaErrorCode;
}
export type CellValue = NumericValue | ErrorValue | string | boolean | null;

export function isNumeric(value: CellValue): value is NumericValue {
  return isObject(value) && value.kind === 'number';
}
export function isError(value: CellValue): value is ErrorValue {
  return isObject(value) && value.kind === 'error';
}

export class CalculationError extends Error {
  constructor(readonly code: FormulaErrorCode) {
    super(code);
  }
}

/** What a value compares as: text, a logical, or a record (blank, number or error), as `typeof` sorts them. */
export function valueRepresentation(value: CellValue): 'text' | 'logical' | 'record' {
  if (isString(value)) return 'text';
  return isBoolean(value) ? 'logical' : 'record';
}

export function errorValue(code: FormulaErrorCode): ErrorValue {
  return { kind: 'error', code };
}

/** Finite, portable JSON for host-owned captured calculation context. */
export type JsonValue =
  null | boolean | number | string | JsonValue[] | { [key: string]: JsonValue };

export function assertJsonValue(
  value: unknown,
  maxBytes = 16 * 1024 * 1024,
): asserts value is JsonValue {
  const seen = new Set<object>();
  let bytes = 0;
  function visit(item: unknown, depth: number): asserts item is JsonValue {
    if (depth > 32) throw new TypeError('Host JSON exceeds maximum depth 32.');
    if (item === null || isBoolean(item)) {
      bytes += 5;
      return;
    }
    if (isNumber(item) && Number.isFinite(item)) {
      bytes += 24;
      return;
    }
    if (isString(item)) {
      bytes += new TextEncoder().encode(JSON.stringify(item)).length;
      return;
    }
    if (!isObject(item) || seen.has(item))
      throw new TypeError('Host context must be finite acyclic JSON.');
    const prototype: unknown = Object.getPrototypeOf(item);
    if (!Array.isArray(item) && prototype !== Object.prototype && prototype !== null)
      throw new TypeError('Host context requires plain JSON objects.');
    seen.add(item);
    bytes += 2;
    for (const [key, child] of Object.entries(item)) {
      bytes += key.length * 3 + 4;
      visit(child, depth + 1);
      if (bytes > maxBytes) throw new RangeError('Host JSON exceeds the byte limit.');
    }
    seen.delete(item);
  }
  visit(value, 0);
  if (bytes > maxBytes) throw new RangeError('Host JSON exceeds the byte limit.');
}

const isPlainRecord = (value: unknown): value is object => {
  if (!isObject(value) || Array.isArray(value)) return false;
  const prototype: unknown = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
};

/** A candidate numeric value: any field may be absent or of another type until checked. */
type NumericCandidate = Partial<NumericValue>;

function validMagnitude(cell: NumericCandidate, maxDigits: number): boolean {
  return (
    cell.kind === 'number' &&
    isString(cell.numerator) &&
    isString(cell.denominator) &&
    integerDigitCount(cell.numerator) <= maxDigits &&
    cell.denominator.length <= maxDigits &&
    /^-?(?:0|[1-9]\d*)$/.test(cell.numerator) &&
    /^[1-9]\d*$/.test(cell.denominator)
  );
}
function validPrecision(cell: NumericCandidate): boolean {
  if (!isBoolean(cell.approximate)) return false;
  if (cell.precision === undefined) return !cell.approximate;
  return Number.isInteger(cell.precision) && cell.precision >= 16 && cell.precision <= 1000;
}
const validDimension = ({ dimension }: NumericCandidate) =>
  dimension === undefined ||
  (Array.isArray(dimension) &&
    dimension.length === 7 &&
    Array.from(dimension).every((n) => isNumber(n) && Number.isInteger(n) && Math.abs(n) <= 32));
const validKind = ({ quantityKind }: NumericCandidate) =>
  quantityKind === undefined ||
  (isString(quantityKind) && Boolean(quantityKind) && quantityKind.length <= 128);
const validTemperature = (cell: NumericCandidate) =>
  cell.temperature === undefined ||
  (['absolute', 'difference'].includes(cell.temperature) && isPureTemperature(cell));
const validRevision = ([key, revision]: [string, unknown]) =>
  Boolean(key) &&
  key.length <= 1024 &&
  isString(revision) &&
  Boolean(revision) &&
  revision.length <= 1024;
const validProvenance = ({ provenance }: NumericCandidate) =>
  provenance === undefined ||
  (isPlainRecord(provenance) &&
    Object.keys(provenance).length <= 128 &&
    [...new Map<string, unknown>(Object.entries(provenance))].every(validRevision));

export function assertNumericValue(
  value: unknown,
  maxDigits = 100_000,
): asserts value is NumericValue {
  if (!isPlainRecord(value)) throw new TypeError('Invalid numeric value.');
  checkNumericValue(value, maxDigits);
}

/** The checks behind assertNumericValue, for a value already held as a candidate. */
function checkNumericValue(cell: NumericCandidate, maxDigits: number): void {
  if (
    !validMagnitude(cell, maxDigits) ||
    !validPrecision(cell) ||
    !validDimension(cell) ||
    !validKind(cell) ||
    !validTemperature(cell)
  )
    throw new TypeError('Invalid numeric value or quantity metadata.');
  if (!validProvenance(cell)) throw new TypeError('Invalid numeric provenance.');
}

export function isPureTemperature(value: Pick<NumericValue, 'dimension'>): boolean {
  return value.dimension?.every((n, index) => n === (index === 4 ? 1 : 0)) === true;
}

/** Missing temperature tags in version-1 values mean absolute, never a guessed interval. */
export function normalizeNumericValue(value: NumericValue): NumericValue {
  checkNumericValue(value, 100_000);
  const result: Writable<NumericValue> = {
    ...value,
    numerator: value.numerator === '-0' ? '0' : value.numerator,
  };
  if (value.dimension) result.dimension = [...value.dimension];
  if (value.provenance) result.provenance = { ...value.provenance };
  if (isPureTemperature(value)) result.temperature = value.temperature ?? 'absolute';
  return result;
}

export function mergeNumericProvenance(
  ...values: NumericValue[]
): Record<string, string> | undefined {
  let provenance: Map<string, string> | undefined;
  for (const value of values) {
    if (!value.provenance) continue;
    for (const [key, revision] of Object.entries(value.provenance)) {
      provenance ??= new Map();
      const known = provenance.get(key);
      if (known !== undefined && known !== revision) throw new CalculationError('#VALUE!');
      provenance.set(key, revision);
    }
  }
  if (provenance && provenance.size > 128) throw new CalculationError('#LIMIT!');
  return provenance ? Object.fromEntries(provenance) : undefined;
}
