import { hasAuthoredInput } from '../model/authored-cell.js';
import { isBoolean, isNumber, isObject, isString } from '../model/decoding.js';
import { calculationFormats, worksheetCalculationExtent } from '../model/extent.js';
import { assertWorkbook, type Workbook } from '../model/workbook.js';
import { calculationCellKey, parseCalculationCellKey } from './calculation-cell-key.js';
import { isFormula } from './cell-evaluation.js';
import type { CalculationResult } from './evaluator.js';
import { assertCalculationResult } from './result-validation.js';
import { assertJsonValue, type JsonValue } from './values.js';

export { calculationCellKey } from './calculation-cell-key.js';

export type CalculationCellState = 'pending' | 'ready' | 'unavailable';
export interface ExternalCalculationSnapshot {
  inputKey: string;
  revision: number;
  status: CalculationCellState;
  result?: CalculationResult;
  cellStates?: Record<string, CalculationCellState>;
  hostContext?: JsonValue;
  error?: string;
}
/** Sorted object fields make equivalent JSON inputs share an identity across transports. */
export function orderedJson<T>(value: T): string {
  if (value === undefined) return 'null';
  if (!isObject(value)) return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map(orderedJson).join(',')}]`;
  const fields: [string, unknown][] = Object.entries(value);
  return `{${fields
    .filter(([, field]) => field !== undefined)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
    .map(([key, field]) => `${JSON.stringify(key)}:${orderedJson(field)}`)
    .join(',')}}`;
}
/** Two seeded 53-bit string hashes (cyrb53), as 28 hex digits. Not a cryptographic digest. */
function digest(text: string): string {
  const half = (seed: number) => {
    let h1 = 0xdeadbeef ^ seed,
      h2 = 0x41c6ce57 ^ seed;
    for (let index = 0; index < text.length; index++) {
      const code = text.charCodeAt(index);
      h1 = Math.imul(h1 ^ code, 2654435761);
      h2 = Math.imul(h2 ^ code, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(16).padStart(14, '0');
  };
  return half(0) + half(0x9e3779b9);
}
/**
 * A deterministic freshness token: a short digest of the canonical calculation inputs, so equal
 * inputs share a key across transports. This is deliberately not an authorization signature.
 */
export function workbookCalculationKey(workbook: Workbook): string {
  assertWorkbook(workbook);
  return `wck1-${digest(
    orderedJson(
      workbook.worksheets.map((sheet) => ({
        id: sheet.id,
        name: sheet.name,
        data: sheet.data,
        inputValues: sheet.inputValues,
        extent: worksheetCalculationExtent(sheet),
        rowIds: sheet.rowIds,
        columnIds: sheet.columnIds,
        formats: calculationFormats(sheet),
      })),
    ),
  )}`;
}
const states = new Set(['pending', 'ready', 'unavailable']);
const plainPrototype = <T extends object>(value: T) => {
  const prototype: unknown = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
};
/** Throws unless the value is finite, acyclic JSON of plain objects, absent fields allowed. */
function assertTransportTree<T>(value: T, ancestors = new Set<object>(), depth = 0): void {
  if (depth > 64) throw new TypeError('Calculation publication is nested too deeply.');
  if (value === undefined || value === null || isString(value) || isBoolean(value)) return;
  if (isNumber(value) && Number.isFinite(value)) return;
  if (!isObject(value) || ancestors.has(value))
    throw new TypeError('Calculation publication must contain finite acyclic JSON.');
  if (!Array.isArray(value) && !plainPrototype(value))
    throw new TypeError('Calculation publication must contain plain JSON objects.');
  ancestors.add(value);
  for (const child of new Map<string, unknown>(Object.entries(value)).values())
    assertTransportTree(child, ancestors, depth + 1);
  ancestors.delete(value);
}
const isPlainObject = (value: unknown): value is object => isObject(value) && plainPrototype(value);

/** A candidate snapshot: any field may be absent or of another type until checked. */
type SnapshotCandidate = Partial<ExternalCalculationSnapshot>;

function assertSnapshotFields(snapshot: SnapshotCandidate, workbook: Workbook): void {
  if (snapshot.inputKey !== workbookCalculationKey(workbook))
    throw new TypeError('External calculation input key does not match the workbook.');
  if (
    !isNumber(snapshot.revision) ||
    !Number.isSafeInteger(snapshot.revision) ||
    snapshot.revision < 0 ||
    snapshot.status === undefined ||
    !states.has(snapshot.status)
  )
    throw new TypeError('Invalid calculation revision or status.');
  if (snapshot.error !== undefined && (!isString(snapshot.error) || snapshot.error.length > 8192))
    throw new TypeError('Invalid external calculation error.');
  if (snapshot.hostContext !== undefined) assertJsonValue(snapshot.hostContext);
}

function assertCellStates(
  cellStates: unknown,
  workbook: Workbook,
): asserts cellStates is Record<string, CalculationCellState> {
  if (!isPlainObject(cellStates) || Array.isArray(cellStates))
    throw new TypeError('Invalid calculation cell states.');
  if (Object.keys(cellStates).length > 250_000)
    throw new RangeError('Too many calculation cell states.');
  const sheetIds = new Set(workbook.worksheets.map((sheet) => sheet.id));
  for (const [key, state] of new Map<string, unknown>(Object.entries(cellStates))) {
    const cell = parseCalculationCellKey(key);
    if (!cell || !sheetIds.has(cell[0]) || !isString(state) || !states.has(state))
      throw new TypeError('Invalid calculation cell state.');
  }
}

/** Ready cells with authored input publish a value; pending or unavailable cells publish none. */
function assertPublishedCells(snapshot: SnapshotCandidate, workbook: Workbook): void {
  for (const sheet of workbook.worksheets) {
    const values = snapshot.result?.worksheets.find((entry) => entry.id === sheet.id)?.values;
    sheet.data.forEach((row, y) =>
      row.forEach((input, x) => {
        const state = snapshot.cellStates?.[calculationCellKey(sheet.id, x, y)] ?? snapshot.status;
        const result = values?.[y]?.[x];
        const missing = result === undefined || (result === null && !isFormula(input));
        if (state === 'ready' && missing && hasAuthoredInput(sheet, x, y))
          throw new TypeError('Ready authored cells require calculated values.');
        if (state !== 'ready' && result !== null && result !== undefined)
          throw new TypeError('Pending or unavailable cells cannot publish cached values.');
      }),
    );
  }
}

export function assertExternalCalculationSnapshot(
  value: unknown,
  workbook: Workbook,
): asserts value is ExternalCalculationSnapshot {
  if (!isObject(value) || Array.isArray(value))
    throw new TypeError('Invalid external calculation snapshot.');
  if (!isPlainObject(value))
    throw new TypeError('External calculation snapshots must be plain objects.');
  assertTransportTree(value);
  if (new TextEncoder().encode(JSON.stringify(value)).length > 16 * 1024 * 1024)
    throw new RangeError('External calculation snapshot exceeds the transport byte limit.');
  // A candidate: the checks below validate each field before use.
  const snapshot: SnapshotCandidate = value;
  assertSnapshotFields(snapshot, workbook);
  if (snapshot.cellStates !== undefined) assertCellStates(snapshot.cellStates, workbook);
  if (snapshot.status === 'ready' && !snapshot.result)
    throw new TypeError('Ready calculations require a result.');
  if (snapshot.result) assertCalculationResult(snapshot.result, workbook);
  assertPublishedCells(snapshot, workbook);
}

interface DependencyIndex {
  /** Cells pending whatever was edited: every cell whose dependencies are unknown. */
  unrecorded: string[];
  /** Cells that read the used extent of a worksheet, by worksheet id. */
  extentReaders: [string, string[]][];
  /** Reverse dependencies: the cells that read each cell. */
  dependents: Map<string, string[]>;
}
const dependencyIndexes = new WeakMap<CalculationResult, DependencyIndex>();
/** Built once per result, so a keystroke walks only what its draft cell reaches (SE-PERF-2.1). */
function dependencyIndex(result: CalculationResult): DependencyIndex {
  const cached = dependencyIndexes.get(result);
  if (cached) return cached;
  const recorded = result.dependencies?.cells,
    unrecorded: string[] = [],
    dependents = new Map<string, string[]>();
  // With formula scope, a cell without an entry is a value cell, which reads nothing.
  if (result.dependencies?.scope !== 'formulas')
    for (const sheet of result.worksheets)
      sheet.values.forEach((row, y) =>
        row.forEach((_cell, x) => {
          const key = calculationCellKey(sheet.id, x, y);
          if (!recorded || !Object.hasOwn(recorded, key)) unrecorded.push(key);
        }),
      );
  for (const [key, dependencies] of Object.entries(recorded ?? {}))
    for (const dependency of dependencies) {
      const list = dependents.get(dependency);
      if (list) list.push(key);
      else dependents.set(dependency, [key]);
    }
  const index = {
    unrecorded,
    extentReaders: Object.entries(result.dependencies?.extents ?? {}),
    dependents,
  };
  dependencyIndexes.set(result, index);
  return index;
}

/** Invalidates only formulas whose actually-read dependencies lead to an edited cell. */
export function pendingCalculationCells(
  result: CalculationResult | null,
  edited: readonly string[],
  extentChanges: readonly string[] = [],
): Set<string> {
  const pending = new Set(edited);
  if (!result) return pending;
  const { unrecorded, extentReaders, dependents } = dependencyIndex(result);
  for (const key of unrecorded) pending.add(key);
  if (!result.dependencies) return pending;
  if (extentChanges.length)
    for (const [key, sheets] of extentReaders)
      if (sheets.some((sheet) => extentChanges.includes(sheet))) pending.add(key);
  const queue = [...pending];
  for (let index = 0; index < queue.length; index++)
    for (const dependent of dependents.get(queue[index]) ?? [])
      if (!pending.has(dependent)) {
        pending.add(dependent);
        queue.push(dependent);
      }
  return pending;
}
