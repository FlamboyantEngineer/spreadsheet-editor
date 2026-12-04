import { SUPPORTED_FUNCTIONS } from '../calculation/evaluator.js';
import { isString } from '../model/decoding.js';
import type { ExcelFormulaCapabilities, ExcelHostFunction } from './contracts.js';

const MAX_FUNCTIONS = 128;
const MAX_ALIASES = 16;
const NAME = /^[A-Za-z_][A-Za-z0-9_.]{0,127}$/;
/** A plain data object: not an array, a class instance or a value from another realm's prototype. */
function isPlainObject<T>(value: T): value is NonNullable<T> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false;
  const prototype: unknown = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

/** Capabilities cross a process boundary as data; callbacks and implicit host catalogs are forbidden. */
export function validateFormulaCapabilities(value: unknown): ExcelFormulaCapabilities {
  if (value === undefined) return { hostFunctions: [] };
  if (!isPlainObject(value)) throw new TypeError('Excel formula capabilities must be an object.');
  const candidate = value as ExcelFormulaCapabilities;
  if (
    Object.keys(candidate).some((key) => key !== 'hostFunctions') ||
    !Array.isArray(candidate.hostFunctions) ||
    candidate.hostFunctions.length > MAX_FUNCTIONS
  )
    throw new TypeError('Excel formula capabilities need at most 128 host functions.');
  const names = new Set<string>();
  const name = (input: unknown) => {
    if (!isString(input) || !NAME.test(input))
      throw new TypeError('Excel host function names must be bounded formula identifiers.');
    const normalized = input.toUpperCase();
    if (SUPPORTED_FUNCTIONS.includes(normalized))
      throw new TypeError(`Excel host capabilities cannot override built-in ${normalized}.`);
    if (names.has(normalized)) throw new TypeError(`Duplicate Excel host function: ${normalized}.`);
    names.add(normalized);
    return normalized;
  };
  const hostFunctions = candidate.hostFunctions.map((entry): ExcelHostFunction => {
    if (
      !isPlainObject(entry) ||
      Object.keys(entry).some((key) => !['name', 'aliases', 'capturedText'].includes(key)) ||
      (entry.aliases !== undefined &&
        (!Array.isArray(entry.aliases) || entry.aliases.length > MAX_ALIASES)) ||
      (entry.capturedText !== undefined && !['plain', 'html-to-text'].includes(entry.capturedText))
    )
      throw new TypeError('Invalid Excel host function descriptor.');
    const hostFunction: ExcelHostFunction = {
      name: name(entry.name),
      capturedText: entry.capturedText ?? 'plain',
    };
    if (entry.aliases) hostFunction.aliases = entry.aliases.map(name);
    return hostFunction;
  });
  return { hostFunctions };
}

export function hostFunctionMap(capabilities: ExcelFormulaCapabilities) {
  const functions = new Map<string, ExcelHostFunction>();
  for (const descriptor of capabilities.hostFunctions)
    for (const name of [descriptor.name, ...(descriptor.aliases ?? [])])
      functions.set(name, descriptor);
  return functions;
}
