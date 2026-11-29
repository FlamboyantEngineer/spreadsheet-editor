import {
  arity,
  checked,
  fail,
  flat,
  type FunctionCall,
  type FunctionImpl,
  integer,
  matrix,
  number,
  scalar,
  truth,
  type Value,
  zeroOf,
} from './function-call.js';
import { type CellValue, isError } from './values.js';
import { compileWildcard, hasWildcard } from './wildcard.js';

function transpose(call: FunctionCall) {
  arity(call, 1);
  const rows = matrix(call.args[0]);
  return Array.from({ length: rows[0]?.length ?? 0 }, (_, x) => rows.map((row) => row[x] ?? null));
}

function position(call: FunctionCall, value: Value, minimum = 0): number {
  const numeric = number(call, value);
  if (numeric.dimension || numeric.quantityKind) fail();
  const whole = BigInt(numeric.numerator) / BigInt(numeric.denominator);
  if (whole < BigInt(minimum)) fail(minimum === 0 ? '#REF!' : '#VALUE!');
  if (whole > 1048576n) fail('#REF!');
  return Number(whole);
}

function index(call: FunctionCall) {
  arity(call, 2, 3);
  const { args } = call;
  const rows = matrix(args[0]),
    height = rows.length,
    width = rows[0]?.length ?? 0;
  let row = position(call, args[1]),
    column = args[2] === undefined ? 1 : position(call, args[2]);
  if (args[2] === undefined && height === 1) {
    column = row;
    row = 1;
  }
  if (row > height || column > width || !height || !width) fail('#REF!');
  if (row === 0 && column === 0) return rows;
  if (row === 0) return rows.map((values) => [values[column - 1] ?? null]);
  if (column === 0) return [rows[row - 1]];
  return rows[row - 1][column - 1] ?? null;
}

const LOOKUP_ARITY: Readonly<Record<string, readonly [number, number]>> = {
  MATCH: [2, 3],
  LOOKUP: [2, 3],
  VLOOKUP: [3, 4],
  HLOOKUP: [3, 4],
};

function lookupEntries(call: FunctionCall, rows: CellValue[][]): CellValue[] {
  if (call.name === 'VLOOKUP') return rows.map((row) => row[0] ?? null);
  if (call.name === 'HLOOKUP') return rows[0] ?? [];
  if (rows.length > 1 && (rows[0]?.length ?? 0) > 1) fail('#N/A');
  return flat(call.args[1]);
}

/** A two-argument LOOKUP searches the first line on the longer axis and reads the last. */
function lookupVectors(call: FunctionCall, rows: CellValue[][]): [CellValue[], CellValue[]] {
  if (call.args[2] !== undefined) return [flat(call.args[1]), flat(call.args[2])];
  const width = rows[0]?.length ?? 0;
  if (width > rows.length) return [rows[0], rows[rows.length - 1]];
  return [rows.map((row) => row[0] ?? null), rows.map((row) => row[width - 1] ?? null)];
}

/** 0 for an exact match, 1 for the last entry not above the target, -1 for not below it. */
function lookupMode(call: FunctionCall): number {
  const { name, args } = call;
  if (name === 'MATCH') return args[2] === undefined ? 1 : integer(call, args[2], [-1, 1]);
  return name === 'LOOKUP' || args[3] === undefined || truth(args[3]) ? 1 : 0;
}

function lookupMatcher(call: FunctionCall, target: CellValue, mode: number) {
  if (mode === 1) return (entry: CellValue) => call.compare(entry, target) <= 0;
  if (mode === -1) return (entry: CellValue) => call.compare(entry, target) >= 0;
  if (typeof target !== 'string') return (entry: CellValue) => call.compare(entry, target) === 0;
  const pattern = hasWildcard(target) ? compileWildcard(target) : null;
  return (entry: CellValue) => {
    const value = checked(entry);
    return (
      typeof value === 'string' &&
      (pattern ? pattern(value) >= 0 : call.compare(value, target) === 0)
    );
  };
}

function lookupOutput(call: FunctionCall, rows: CellValue[][], found: number): CellValue {
  const { name, args } = call;
  if (name === 'MATCH') return call.math.parse(String(found + 1));
  const output = position(call, args[2], 1) - 1;
  const result = name === 'VLOOKUP' ? rows[found]?.[output] : rows[output]?.[found];
  if (result === undefined) fail('#REF!');
  return result ?? zeroOf(call);
}

function lookup(call: FunctionCall) {
  const { name, args } = call;
  arity(call, ...LOOKUP_ARITY[name]);
  const target = checked(scalar(args[0])),
    rows = matrix(args[1]);
  const [entries, results] =
    name === 'LOOKUP' ? lookupVectors(call, rows) : [lookupEntries(call, rows)];
  const mode = lookupMode(call);
  const matches = lookupMatcher(call, target, mode);
  let found = -1;
  for (let i = 0; i < entries.length; i++) {
    const entry = entries[i];
    if (
      name === 'LOOKUP' &&
      (entry === null ||
        isError(entry) ||
        (typeof target === 'string' && typeof entry !== 'string'))
    )
      continue;
    if (!matches(entry)) continue;
    found = i;
    if (mode === 0) break;
  }
  if (found < 0) fail('#N/A');
  if (results) {
    if (found >= results.length) fail('#N/A');
    return results[found] ?? zeroOf(call);
  }
  return lookupOutput(call, rows, found);
}

export const LOOKUP_FUNCTIONS: Readonly<Record<string, FunctionImpl>> = {
  TRANSPOSE: transpose,
  INDEX: index,
  MATCH: lookup,
  LOOKUP: lookup,
  VLOOKUP: lookup,
  HLOOKUP: lookup,
};
