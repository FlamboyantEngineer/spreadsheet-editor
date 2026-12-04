// The runtime checks that decode stored JSON, host callbacks and responses into model types.
// Each is a type predicate, so a check narrows the value it tests for the code that follows.

export function isString(value: unknown): value is string {
  return typeof value === 'string';
}

export function isNumber(value: unknown): value is number {
  return typeof value === 'number';
}

export function isBoolean(value: unknown): value is boolean {
  return typeof value === 'boolean';
}

/** Any non-null object, arrays included. */
export function isObject(value: unknown): value is object {
  return typeof value === 'object' && value !== null;
}

/** A date object from any realm: ExcelJS and structured clones may hand over another realm's `Date`. */
export function isDate<T>(value: T): value is T & Date {
  return Object.prototype.toString.call(value) === '[object Date]';
}
