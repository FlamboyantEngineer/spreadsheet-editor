import { SUPPORTED_FUNCTIONS } from '../calculation/evaluator.js';
import { isString } from '../model/decoding.js';
import type { ExcelFormulaCapabilities, ExcelHostFunction } from './contracts.js';

const MAX_FUNCTIONS = 128;
const MAX_ALIASES = 16;
const NAME = /^[A-Za-z_][A-Za-z0-9_.]{0,127}$/;
/** A plain data object: not an array, a class instance or a value from another realm's prototype. */
function isPlainObject(value: unknown): value is object {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false;
  const prototype: unknown = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function isList(value: unknown): value is readonly unknown[] {
  return Array.isArray(value);
}

const CAPTURED_TEXT = ['plain', 'html-to-text'] as const;
const DESCRIPTOR_KEYS = ['name', 'aliases', 'capturedText'] as const;

function isCapturedText(value: unknown): value is NonNullable<ExcelHostFunction['capturedText']> {
  return CAPTURED_TEXT.some((known) => known === value);
}

/** Capabilities cross a process boundary as data; callbacks and implicit host catalogs are forbidden. */
// oxlint-disable-next-line anti-slop/no-unknown-parameters -- this is the boundary parser: it reads host and process data
export function validateFormulaCapabilities(value: unknown): ExcelFormulaCapabilities {
  if (value === undefined) return { hostFunctions: [] };
  if (!isPlainObject(value)) throw new TypeError('Excel formula capabilities must be an object.');
  const listed = 'hostFunctions' in value ? value.hostFunctions : undefined;
  if (
    Object.keys(value).some((key) => key !== 'hostFunctions') ||
    !isList(listed) ||
    listed.length > MAX_FUNCTIONS
  )
    throw new TypeError('Excel formula capabilities need at most 128 host functions.');
  const names = new Set<string>();
  const name = <T>(input: T) => {
    if (!isString(input) || !NAME.test(input))
      throw new TypeError('Excel host function names must be bounded formula identifiers.');
    const normalized = input.toUpperCase();
    if (SUPPORTED_FUNCTIONS.includes(normalized))
      throw new TypeError(`Excel host capabilities cannot override built-in ${normalized}.`);
    if (names.has(normalized)) throw new TypeError(`Duplicate Excel host function: ${normalized}.`);
    names.add(normalized);
    return normalized;
  };
  const hostFunctions = listed.map((entry): ExcelHostFunction => {
    if (
      !isPlainObject(entry) ||
      Object.keys(entry).some((key) => !DESCRIPTOR_KEYS.some((known) => known === key))
    )
      throw new TypeError('Invalid Excel host function descriptor.');
    const aliases = 'aliases' in entry ? entry.aliases : undefined;
    const capturedText = 'capturedText' in entry ? entry.capturedText : undefined;
    if (
      (aliases !== undefined && (!isList(aliases) || aliases.length > MAX_ALIASES)) ||
      (capturedText !== undefined && !isCapturedText(capturedText))
    )
      throw new TypeError('Invalid Excel host function descriptor.');
    const hostFunction: ExcelHostFunction = {
      name: name('name' in entry ? entry.name : undefined),
      capturedText: capturedText ?? 'plain',
    };
    if (isList(aliases)) hostFunction.aliases = aliases.map(name);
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
