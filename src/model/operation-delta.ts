import { orderedJson } from '../calculation/publication.js';
import { isString } from './decoding.js';
import type { Workbook, Worksheet } from './workbook.js';

export class WorkbookOperationConflict extends Error {
  constructor(public readonly path: string) {
    super(`The workbook changed concurrently at ${path}.`);
    this.name = 'WorkbookOperationConflict';
  }
}

/** Equality by ordered JSON, so key order never makes two authored values differ. */
export const equal = <A, B>(a: A, b: B) => Object.is(a, b) || orderedJson(a) === orderedJson(b);

/** The state an operation saw before it ran, and the state it left. */
interface DeltaSides {
  before: unknown;
  after: unknown;
}

// The merge is structural: it walks authored JSON whatever model type holds it, so its values
// stay `unknown` and its objects open records until `delta` hands back the caller's type.
// oxlint-disable-next-line quality/no-unsafe-dictionary-type -- a structural merge reads any authored object
type Entity = Record<string, unknown> & { id: string };
// oxlint-disable-next-line quality/no-unsafe-dictionary-type -- a structural merge reads any authored object
type Fields = Record<string, unknown>;
/** One three-way merge: the current value and the operation's sides, at a conflict path. */
interface Merge<Current = unknown, Side = Current> {
  current: Current;
  before: Side;
  after: Side;
  path: string;
}

const object = <T>(value: T): value is T & Fields =>
  !!value && typeof value === 'object' && !Array.isArray(value);
const optionalObject = (value: unknown): value is Fields | undefined =>
  value === undefined || object(value);
const entities = <T>(value: T[]): value is (T & Entity)[] =>
  value.every((item) => object(item) && isString(item.id));
const rational = <T>(value: T) => object(value) && ('numerator' in value || 'denominator' in value);
const listMerge = (merge: Merge): merge is Merge<unknown[]> =>
  [merge.current, merge.before, merge.after].every((value) => Array.isArray(value));
const objectMerge = (merge: Merge): merge is Merge<Fields, Fields | undefined> =>
  optionalObject(merge.before) && optionalObject(merge.after) && object(merge.current);

/** A list one side lacks merges as an empty list when the current value is a list. */
function withEmptyLists(merge: Merge): Merge {
  if (!Array.isArray(merge.current)) return merge;
  return {
    ...merge,
    before: merge.before === undefined && Array.isArray(merge.after) ? [] : merge.before,
    after: merge.after === undefined && Array.isArray(merge.before) ? [] : merge.after,
  };
}

/** Removes or updates one entity the operation saw, in the merged list. */
function changeEntity(
  result: Map<string, Entity>,
  { previous, next, path }: { previous: Entity; next: Entity | undefined; path: string },
) {
  const current = result.get(previous.id);
  const at = `${path}/${previous.id}`;
  if (!next) {
    if (!current) return;
    if (!equal(current, previous)) throw new WorkbookOperationConflict(at);
    result.delete(previous.id);
  } else if (!equal(previous, next)) {
    if (!current) throw new WorkbookOperationConflict(at);
    result.set(previous.id, delta(current, { before: previous, after: next }, at));
  }
}

/** Adds one entity the operation introduced, unless the same entity is already there. */
function addEntity(result: Map<string, Entity>, next: Entity, path: string) {
  const existing = result.get(next.id);
  if (existing && !equal(existing, next)) throw new WorkbookOperationConflict(`${path}/${next.id}`);
  if (!existing) result.set(next.id, structuredClone(next));
}

function mergeEntities({ current, before, after, path }: Merge<Entity[]>): Entity[] {
  const result = new Map(structuredClone(current).map((item) => [item.id, item]));
  const afterById = new Map(after.map((item) => [item.id, item]));
  for (const previous of before) {
    changeEntity(result, { previous, next: afterById.get(previous.id), path });
    afterById.delete(previous.id);
  }
  for (const next of afterById.values()) addEntity(result, next, path);
  return [...result.values()];
}

// oxlint-disable-next-line quality/no-unknown-returns -- a merged list item is whatever authored JSON it held
function mergeLists({ current, before, after, path }: Merge<unknown[]>): unknown {
  if (entities(before) && entities(after) && entities(current))
    return mergeEntities({ current, before, after, path });
  if ([...before, ...after, ...current].every((item) => isString(item)))
    return [
      ...new Set([
        ...current.filter((item) => !before.includes(item) || after.includes(item)),
        ...after.filter((item) => !before.includes(item)),
      ]),
    ].sort((left, right) =>
      String(left) < String(right) ? -1 : String(left) > String(right) ? 1 : 0,
    );
  // Sparse geometry arrays retain unrelated column properties at their stable current indexes.
  if (before.length === after.length && current.length === before.length)
    return current.map((value, index) =>
      mergeDelta(value, { before: before[index], after: after[index] }, `${path}/${index}`),
    );
  throw new WorkbookOperationConflict(path);
}

function mergeObjects({ current, before, after, path }: Merge<Fields, Fields | undefined>) {
  const updated = after ?? {};
  const result = structuredClone(current);
  for (const key of new Set([...Object.keys(before ?? {}), ...Object.keys(updated)])) {
    const value = mergeDelta(
      current[key],
      { before: before?.[key], after: updated[key] },
      `${path}/${key}`,
    );
    if (value === undefined) delete result[key];
    else result[key] = value;
  }
  return after === undefined && !Object.keys(result).length ? undefined : result;
}

/**
 * Three-way authored deltas: arrays of entities merge by ID; primitive sets by membership.
 * The current value and both sides share one type, and so does the result.
 */
export function delta<T>(current: T, sides: { before: T; after: T }, path: string): T {
  // SAFETY: every branch returns a clone of `current` or `sides.after`, or merges the three
  // values list item by list item and field by field, so the result has the type they share.
  // oxlint-disable-next-line typescript/no-unsafe-type-assertion -- the structural merge's one way back to the caller's type
  return mergeDelta(current, sides, path) as T;
}

// oxlint-disable-next-line anti-slop/no-unknown-parameters, quality/no-unknown-returns -- the structural merge's recursion over authored JSON
function mergeDelta(current: unknown, sides: DeltaSides, path: string): unknown {
  if (equal(sides.before, sides.after)) return structuredClone(current);
  if (equal(current, sides.before) || equal(current, sides.after))
    return structuredClone(sides.after);
  const merge = withEmptyLists({ current, before: sides.before, after: sides.after, path });
  if (rational(merge.before) || rational(merge.after)) throw new WorkbookOperationConflict(path);
  if (listMerge(merge)) return mergeLists(merge);
  if (objectMerge(merge)) return mergeObjects(merge);
  throw new WorkbookOperationConflict(path);
}

export function sheetOf(workbook: Workbook, id: string): Worksheet {
  const sheet = workbook.worksheets.find((sheet) => sheet.id === id);
  if (!sheet) throw new WorkbookOperationConflict(`worksheets/${id}`);
  return sheet;
}
