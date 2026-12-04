import { ownEntry } from '../model/own-entry.js';
import { requireDefined } from '../model/require-defined.js';
import type { Writable } from '../model/writable.js';
import { UNIT_DEFINITIONS, type UnitConversionDefinition } from './unit-catalog.js';
import {
  CalculationError,
  mergeNumericProvenance,
  type NumericValue,
  TEXT_COLLATOR,
} from './values.js';

export type Dimension = readonly [number, number, number, number, number, number, number];
export const none: Dimension = [0, 0, 0, 0, 0, 0, 0];
/** A dimension whose seven base exponents are `exponent` applied to each of `d`'s in turn. */
export function mapDimension(
  d: Dimension,
  exponent: (power: number, index: number) => number,
): Dimension {
  return [
    exponent(d[0], 0),
    exponent(d[1], 1),
    exponent(d[2], 2),
    exponent(d[3], 3),
    exponent(d[4], 4),
    exponent(d[5], 5),
    exponent(d[6], 6),
  ];
}
export const dimensions = {
  length: [1, 0, 0, 0, 0, 0, 0],
  mass: [0, 1, 0, 0, 0, 0, 0],
  time: [0, 0, 1, 0, 0, 0, 0],
  temperature: [0, 0, 0, 0, 1, 0, 0],
  area: [2, 0, 0, 0, 0, 0, 0],
  volume: [3, 0, 0, 0, 0, 0, 0],
  velocity: [1, 0, -1, 0, 0, 0, 0],
  speed: [1, 0, -1, 0, 0, 0, 0],
  acceleration: [1, 0, -2, 0, 0, 0, 0],
  force: [1, 1, -2, 0, 0, 0, 0],
  pressure: [-1, 1, -2, 0, 0, 0, 0],
  energy: [2, 1, -2, 0, 0, 0, 0],
  power: [2, 1, -3, 0, 0, 0, 0],
  frequency: [0, 0, -1, 0, 0, 0, 0],
  electrical: [0, 0, 0, 1, 0, 0, 0],
  light: [0, 0, 0, 0, 0, 0, 1],
  amountofsubstance: [0, 0, 0, 0, 0, 1, 0],
  angle: none,
  datastorage: none,
  information: none,
  dimensionless: none,
  ratio: none,
} satisfies Record<string, Dimension>;
const baseDimensions = {
  m: dimensions.length,
  kg: dimensions.mass,
  s: dimensions.time,
  A: dimensions.electrical,
  K: dimensions.temperature,
  mol: dimensions.amountofsubstance,
  cd: dimensions.light,
  rad: none,
  bit: none,
  N: dimensions.force,
  Pa: dimensions.pressure,
  J: dimensions.energy,
  W: dimensions.power,
  Hz: dimensions.frequency,
  C: [0, 0, 1, 1, 0, 0, 0],
  V: [2, 1, -3, -1, 0, 0, 0],
  ohm: [2, 1, -3, -2, 0, 0, 0],
  F: [-2, -1, 4, 2, 0, 0, 0],
  H: [2, 1, -2, -2, 0, 0, 0],
} satisfies Record<string, Dimension>;

export interface Definition {
  conversion: Readonly<UnitConversionDefinition>;
  quantityKind?: string;
}
function categoryKind(category: string): Pick<Definition, 'quantityKind'> {
  if (['energy', 'frequency', 'angle'].includes(category)) return { quantityKind: category };
  return category === 'dataStorage' ? { quantityKind: 'information' } : {};
}
/** Every spelling of a catalog unit; bare C and F stay coulomb and farad, not temperatures. */
const catalogEntries = Object.entries(UNIT_DEFINITIONS).flatMap(([category, data]) =>
  data.units.flatMap((unit) =>
    [...new Set([...unit.input, unit.display])].flatMap((alias): [string, Definition][] =>
      category === 'temperature' && ['C', 'F'].includes(alias)
        ? []
        : [[alias, { conversion: unit.conversion, ...categoryKind(category) }]],
    ),
  ),
);
/** Catalog units by every spelling; a Map, so unit names never meet inherited members. */
export const definitions = new Map<string, Definition>(catalogEntries);
for (const [alias, canonical] of [
  ['degC', '°C'],
  ['degF', '°F'],
  ['ohm', 'Ω'],
  ['bit', 'b'],
  ['bits', 'b'],
])
  definitions.set(alias, requireDefined(definitions.get(canonical)));

export const same = (a: Dimension, b: Dimension) => a.every((v, i) => v === b[i]);
export const dimensionOf = (v: NumericValue): Dimension => v.dimension ?? none;
export const scalar = (v: NumericValue) => !dimensionOf(v).some(Boolean) && !v.quantityKind;
export function raw(v: NumericValue): NumericValue {
  const plain: Writable<NumericValue> = {
    kind: 'number',
    numerator: v.numerator,
    denominator: v.denominator,
    approximate: v.approximate,
  };
  if (v.precision !== undefined) plain.precision = v.precision;
  return plain;
}
/** The angle and information powers a quantity kind spells, by kind name. */
export function nonSIKindPowers(kind?: string): Map<string, number> {
  const powers = new Map<string, number>();
  if (
    !kind ||
    !/^(?:angle|information)(?:\^-?\d+)?(?:\*(?:angle|information)(?:\^-?\d+)?)*$/.test(kind)
  )
    return powers;
  for (const token of kind.split('*')) {
    const [name, power] = token.split('^');
    powers.set(name, (powers.get(name) ?? 0) + Number(power ?? 1));
  }
  return powers;
}
export function kindsFromPowers(powers: ReadonlyMap<string, number>): string | undefined {
  return (
    [...powers]
      .filter(([, n]) => n)
      .sort(([a], [b]) => TEXT_COLLATOR.compare(a, b))
      .map(([kind, n]) => (n === 1 ? kind : `${kind}^${n}`))
      .join('*') || undefined
  );
}
/** Earlier workbooks may spell a product's non-SI factors in a different order. */
export function sameQuantityKind(a?: string, b?: string): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  const canonical = kindsFromPowers(nonSIKindPowers(a));
  return canonical !== undefined && canonical === kindsFromPowers(nonSIKindPowers(b));
}
export function combineKinds(
  a: NumericValue,
  b: NumericValue,
  subtract = false,
): string | undefined {
  const powers = nonSIKindPowers(a.quantityKind);
  for (const [kind, power] of nonSIKindPowers(b.quantityKind))
    powers.set(kind, (powers.get(kind) ?? 0) + (subtract ? -power : power));
  return kindsFromPowers(powers);
}

/** What a quantity carries besides its magnitude. */
interface QuantityParts {
  dimension: Dimension;
  quantityKind?: string;
  temperature?: NumericValue['temperature'];
  provenance?: Record<string, string>;
}
/** A magnitude with the given dimension, kind, temperature role and provenance. */
export function attach(
  value: NumericValue,
  { dimension, quantityKind, temperature, provenance }: QuantityParts,
): NumericValue {
  if (dimension.some((n) => Math.abs(n) > 32)) throw new CalculationError('#LIMIT!');
  if (provenance && Object.keys(provenance).length > 128) throw new CalculationError('#LIMIT!');
  const role = temperature || (same(dimension, dimensions.temperature) ? 'difference' : undefined);
  const result: Writable<NumericValue> = raw(value);
  if (dimension.some(Boolean)) result.dimension = dimension;
  if (quantityKind) result.quantityKind = quantityKind;
  if (role) result.temperature = role;
  if (provenance) result.provenance = provenance;
  return result;
}
/** Keeps every source revision that contributed to a numerical result. */
export function keepProvenance(result: NumericValue, ...sources: NumericValue[]): NumericValue {
  const provenance = mergeNumericProvenance(result, ...sources);
  return provenance ? { ...result, provenance } : result;
}
export function canonicalDimension(expression: string): Dimension {
  let result: Dimension = none,
    sign = 1;
  for (const token of expression
    .replaceAll('²', '^2')
    .replaceAll('³', '^3')
    .split(/([*/])|\s+/)
    .filter(Boolean)) {
    if (token === '*' || token === '/') {
      sign = token === '/' ? -1 : 1;
      continue;
    }
    const match = /^([\p{L}]+)(?:\^(-?\d+))?$/u.exec(token);
    const base = match && ownEntry(baseDimensions, match[1]);
    if (!match || !base) throw new CalculationError('#VALUE!');
    const exponent = Number(match[2] ?? 1) * sign;
    result = mapDimension(result, (n, i) => n + base[i] * exponent);
  }
  return result;
}
