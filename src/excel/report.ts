import { isNumber, isObject, isString } from '../model/decoding.js';
import type { XlsxReport, XlsxWarning } from './contracts.js';

const DISPOSITIONS: readonly XlsxWarning['disposition'][] = [
  'skipped',
  'not-imported',
  'stored-value',
  'not-exported',
];
const COUNTS = ['worksheets', 'cells', 'formulas', 'mergedRanges'] as const;

function isWarning(value: unknown): value is XlsxWarning {
  if (!isObject(value)) return false;
  const fields = new Map<string, unknown>(Object.entries(value));
  const locations = fields.get('locations');
  return (
    isString(fields.get('code')) &&
    DISPOSITIONS.some((known) => known === fields.get('disposition')) &&
    isString(fields.get('message')) &&
    isNumber(fields.get('count')) &&
    Array.isArray(locations) &&
    locations.every(isString)
  );
}

/** A conversion report from the Excel process: its counts and grouped warnings. */
export function isXlsxReport(value: unknown): value is XlsxReport {
  if (!isObject(value)) return false;
  const fields = new Map<string, unknown>(Object.entries(value));
  const warnings = fields.get('warnings');
  return (
    COUNTS.every((name) => isNumber(fields.get(name))) &&
    Array.isArray(warnings) &&
    warnings.every(isWarning)
  );
}
