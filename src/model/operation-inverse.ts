import { isString } from './decoding.js';
import { invertCellSlots } from './operation-cell-slots.js';
import { equal } from './operation-delta.js';
import type { WorkbookOperation } from './operations.js';
import { moveReviewReferences, type ReviewReferenceMove } from './review-reference-move.js';

type CellsOperation = Extract<WorkbookOperation, { kind: 'cells' }>;
type LinesOperation = Extract<WorkbookOperation, { kind: 'lines' }>;
function invertCells(operation: CellsOperation, structural = false): CellsOperation {
  const changes = operation.changes.map(({ inverseBaselineValue, ...change }) => ({
    ...change,
    address: change.beforeAddress ?? change.address,
    ...(change.beforeAddress !== undefined && { beforeAddress: change.address }),
    before: {
      ...structuredClone(change.after),
      value: inverseBaselineValue ?? change.after.value,
    },
    after: structuredClone(change.before),
    // The forward move already produced this formula when an inverse is itself undone.
    ...(structural &&
      !equal(change.before, change.after) &&
      isString(change.after.value) && { inverseBaselineValue: change.after.value }),
  }));
  const slots = operation.shape && invertCellSlots(operation.shape);
  return { ...operation, changes, ...(slots && { shape: slots }) };
}

function reverseLine(operation: LinesOperation): LinesOperation {
  return {
    ...operation,
    preparation: undefined,
    dataRows: operation.dataRows && {
      before: operation.dataRows.after,
      after: operation.dataRows.before,
    },
    action: operation.action === 'insert' ? 'delete' : 'insert',
    beforeGeometry: operation.afterGeometry,
    afterGeometry: operation.beforeGeometry,
    beforeMerges: operation.afterMerges,
    afterMerges: operation.beforeMerges,
  };
}

/** Data and layout restored by the inverse line command itself. */
function restoredLayout(operation: LinesOperation): WorkbookOperation[] {
  const { sheetId } = operation;
  const inverse: WorkbookOperation[] = [];
  if (operation.action === 'insert' && operation.deletedCells?.length)
    inverse.push({
      kind: 'cells',
      sheetId,
      changes: operation.deletedCells.map((change) => ({
        ...change,
        before: { value: null },
        after: structuredClone(change.before),
      })),
    });
  if (operation.beforeGeometry && operation.afterGeometry)
    inverse.push({
      kind: 'geometry',
      sheetId,
      before: structuredClone(operation.beforeGeometry),
      after: structuredClone(operation.afterGeometry),
    });
  if (operation.beforeMerges || operation.afterMerges)
    inverse.push({
      kind: 'merges',
      sheetId,
      before: structuredClone(operation.beforeMerges),
      after: structuredClone(operation.afterMerges),
    });
  return inverse;
}

function reverseReviewMove(move: ReviewReferenceMove): ReviewReferenceMove {
  const kind = move.change.kind === 'insert' ? 'delete' : 'insert';
  return { ...move, change: { ...move.change, kind } };
}

function invertOther(operation: WorkbookOperation): WorkbookOperation {
  if (operation.kind === 'sheet-add' || operation.kind === 'sheet-delete')
    return {
      ...operation,
      kind: operation.kind === 'sheet-add' ? 'sheet-delete' : 'sheet-add',
      beforeOrder: [...operation.afterOrder],
      afterOrder: [...operation.beforeOrder],
    };
  if (operation.kind === 'annotations' && operation.inverseReferenceMove) {
    const before = structuredClone(operation.after);
    const move = operation.inverseReferenceMove;
    moveReviewReferences(before, move);
    return {
      kind: 'annotations',
      before,
      after: structuredClone(operation.before),
      inverseReferenceMove: reverseReviewMove(move),
    };
  }
  return 'before' in operation ? swapSides(operation) : operation;
}

/** The same operation with its recorded sides exchanged. */
function swapSides<T extends { before: unknown; after: unknown }>(operation: T): T {
  return {
    ...operation,
    before: structuredClone(operation.after),
    after: structuredClone(operation.before),
  };
}

/** Line commands record their formula and annotation rewrites in the same coordinate frame. */
function lineRewrite(operation: WorkbookOperation): boolean {
  if (operation.kind === 'annotations') return !!operation.inverseReferenceMove;
  return (
    operation.kind === 'cells' &&
    !operation.shape &&
    operation.changes.length > 0 &&
    operation.changes.every((change) => change.beforeAddress !== undefined)
  );
}

function invertGroup([first, ...rewrites]: WorkbookOperation[]): WorkbookOperation[] {
  if (first.kind === 'cells')
    return first.changes.length || first.shape ? [invertCells(first)] : [];
  if (first.kind !== 'lines') return [invertOther(first)];
  if (first.extentOnly)
    return [{ ...first, action: first.action === 'insert' ? 'delete' : 'insert' }];
  const reversed = { ...reverseLine(first), restoreLayout: true as const };
  const inverse: WorkbookOperation[] = [reversed, ...restoredLayout(reversed)];
  for (const rewrite of rewrites.reverse())
    inverse.push(rewrite.kind === 'cells' ? invertCells(rewrite, true) : invertOther(rewrite));
  if (first.preparation)
    inverse.push({
      kind: 'line-frame',
      sheetId: first.sheetId,
      before: first.preparation.after,
      after: first.preparation.before,
    });
  return inverse;
}

/** Rebuild the forward corrections paired with an inverse, keeping the next undo lossless. */
function forwardRewrite(operation: WorkbookOperation): WorkbookOperation[] {
  if (operation.kind === 'annotations' && operation.inverseReferenceMove) {
    const before = structuredClone(operation.after);
    const after = structuredClone(before);
    const move = operation.inverseReferenceMove;
    moveReviewReferences(after, move);
    return [{ kind: 'annotations', before, after, inverseReferenceMove: reverseReviewMove(move) }];
  }
  if (operation.kind !== 'cells') return [];
  const changes = operation.changes.map((change) => ({
    ...change,
    address: change.beforeAddress ?? change.address,
    beforeAddress: change.address,
    before: structuredClone(change.after),
    // Legacy records omit the forward formula. Let the move supply it and retain the old
    // undo baseline in a no-op cell patch for the next inversion.
    after:
      change.inverseBaselineValue === undefined
        ? structuredClone(change.after)
        : { ...structuredClone(change.before), value: change.inverseBaselineValue },
    ...(isString(change.before.value) && { inverseBaselineValue: change.before.value }),
  }));
  return [{ ...operation, changes }];
}

function forwardGroup(
  first: LinesOperation,
  rewrites: WorkbookOperation[],
  frame: WorkbookOperation | undefined,
): WorkbookOperation[] {
  const line = reverseLine(first);
  delete line.restoreLayout;
  if (frame?.kind === 'line-frame') line.preparation = { before: frame.after, after: frame.before };
  return [line, ...rewrites.reverse().flatMap(forwardRewrite)];
}

/** Already-emitted restoration patches belong to the inverse line, not to separate user edits. */
function skipRestoredLayout(
  operations: readonly WorkbookOperation[],
  index: number,
  line: LinesOperation,
): number {
  for (const expected of restoredLayout(line)) if (equal(operations[index], expected)) index++;
  return index;
}

/** Read a line command and the correction records generated in its coordinate frame. */
function readLineGroup(
  first: LinesOperation,
  operations: readonly WorkbookOperation[],
  start: number,
) {
  let index = first.restoreLayout ? skipRestoredLayout(operations, start, first) : start;
  const annotation = operations[index];
  // Older undo records put an untagged annotation ahead of the formula corrections.
  // Its ordinary inverse still runs before the forward line move.
  const legacy =
    first.restoreLayout && annotation?.kind === 'annotations' && !annotation.inverseReferenceMove;
  if (legacy) index++;
  const rewrites: WorkbookOperation[] = [];
  while (index < operations.length && lineRewrite(operations[index]))
    rewrites.push(operations[index++]);
  if (!first.restoreLayout) return { inverse: invertGroup([first, ...rewrites]), index };
  const frame = operations[index];
  const paired = frame?.kind === 'line-frame' && frame.sheetId === first.sheetId;
  const inverse = forwardGroup(first, rewrites, paired ? frame : undefined);
  if (legacy) inverse.unshift(invertOther(annotation));
  return { inverse, index: paired ? index + 1 : index };
}

/** Undo commands in reverse order, applying a line's own rewrites after its inverse move. */
export function invertWorkbookOperations(
  operations: readonly WorkbookOperation[],
): WorkbookOperation[] {
  const groups: WorkbookOperation[][] = [];
  for (let index = 0; index < operations.length;) {
    const first = operations[index++];
    if (first.kind === 'lines' && !first.extentOnly) {
      const group = readLineGroup(first, operations, index);
      groups.push(group.inverse);
      index = group.index;
    } else groups.push(invertGroup([first]));
  }
  return groups.reverse().flat();
}
