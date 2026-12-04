import { validateNumberFormat } from '../calculation/cell-format.js';
import { isNumber, isObject, isString } from './decoding.js';
import type { CellFormat } from './review.js';

const FORMAT_KINDS: readonly CellFormat['kind'][] = [
  'general',
  'number',
  'percent',
  'currency',
  'scientific',
  'fraction',
  'date',
  'time',
  'datetime',
  'unit',
];
const TEXT_FIELDS = ['unit', 'inputUnit', 'expectedDimension', 'quantityKind'] as const;

function isFormatKind(kind: unknown): kind is CellFormat['kind'] {
  return FORMAT_KINDS.some((known) => known === kind);
}
function isOptionalString(entry: unknown): entry is string | undefined {
  return entry === undefined || isString(entry);
}

/** Shared by authored cells and serialized suggestion baselines. */
export function assertCellFormat(value: unknown): asserts value is CellFormat {
  if (!isObject(value) || Array.isArray(value)) throw new TypeError('Invalid cell format.');
  const fields = new Map<string, unknown>(Object.entries(value));
  const kind = fields.get('kind');
  const decimals = fields.get('decimals');
  if (
    !isFormatKind(kind) ||
    (kind === 'unit' && !fields.get('unit')) ||
    TEXT_FIELDS.some((name) => {
      const entry = fields.get(name);
      return !isOptionalString(entry) || (entry?.length ?? 0) > 128;
    }) ||
    (decimals !== undefined &&
      (!isNumber(decimals) || !Number.isInteger(decimals) || decimals < 0 || decimals > 100))
  )
    throw new TypeError('Invalid cell format.');
  const locale = fields.get('locale'),
    currency = fields.get('currency');
  if (!isOptionalString(locale)) throw new TypeError('Unsupported cell format locale.');
  if (!isOptionalString(currency)) throw new TypeError('Unsupported cell format currency code.');
  validateNumberFormat(locale, currency);
}
