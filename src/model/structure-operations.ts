import { authoredAddresses, authoredCellState } from './cell-operations.js';
import { isString } from './decoding.js';
import {
  createWorkbookEntityId,
  materializeWorksheetExtent,
  type WorkbookIdFactory,
  type WorksheetExtent,
  worksheetExtent,
} from './extent.js';
import { moveAddress, rewriteStructureReferences } from './formula-references.js';
import { equal } from './operation-delta.js';
import type {
  LinePreparation,
  WorkbookCellChange,
  WorkbookCommandResult,
  WorkbookOperation,
  WorksheetGeometry,
} from './operations.js';
import { requireDefined } from './require-defined.js';
import { createReviewReferenceMove, type ReviewReferenceMove } from './review-reference-move.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import { boundedChange, changeWorkbookStructure, type StructureChange } from './structure.js';
import { copyWorkbook, type Workbook, type Worksheet } from './workbook.js';

type LinesOperation = Extract<WorkbookOperation, { kind: 'lines' }>;

export function annotationOperation(
  before: Workbook,
  after: Workbook,
  inverseReferenceMove?: ReviewReferenceMove,
): WorkbookOperation {
  return {
    kind: 'annotations',
    before: structuredClone({ comments: before.comments, suggestions: before.suggestions }),
    after: structuredClone({ comments: after.comments, suggestions: after.suggestions }),
    ...(inverseReferenceMove && { inverseReferenceMove }),
  };
}
const geometryOf = (sheet: Worksheet): WorksheetGeometry =>
  structuredClone({
    minDimensions: sheet.minDimensions,
    columns: sheet.columns,
    rows: sheet.rows,
    freezeColumns: sheet.freezeColumns,
  });
export function geometryOperation(before: Worksheet, after: Worksheet): WorkbookOperation {
  return {
    kind: 'geometry',
    sheetId: before.id,
    before: geometryOf(before),
    after: geometryOf(after),
  };
}
export function mergeOperation(before: Worksheet, after: Worksheet): WorkbookOperation {
  return {
    kind: 'merges',
    sheetId: before.id,
    before: structuredClone(before.mergeCells),
    after: structuredClone(after.mergeCells),
  };
}
/** Which worksheet command a sheet operation records, and the worksheet it applies to. */
export interface SheetCommand {
  kind: 'sheet-add' | 'sheet-delete' | 'sheet-rename' | 'sheet-reorder';
  /** The added, deleted or renamed worksheet; a reorder names none. */
  sheetId?: string | undefined;
}
export function sheetOperation(
  { kind, sheetId }: SheetCommand,
  before: Workbook,
  after: Workbook,
): WorkbookOperation {
  const beforeOrder = before.worksheets.map((sheet) => sheet.id),
    afterOrder = after.worksheets.map((sheet) => sheet.id);
  if (kind === 'sheet-reorder') return { kind, before: beforeOrder, after: afterOrder };
  const old = before.worksheets.find((sheet) => sheet.id === sheetId),
    next = after.worksheets.find((sheet) => sheet.id === sheetId);
  if (kind === 'sheet-rename') {
    if (!old || !next) throw new RangeError('Unknown worksheet.');
    return { kind, sheetId: old.id, before: old.name, after: next.name };
  }
  const sheet = kind === 'sheet-add' ? next : old;
  if (!sheet) throw new RangeError('Unknown worksheet.');
  return {
    kind,
    sheet: structuredClone(sheet),
    beforeOrder,
    afterOrder,
  };
}

/** Gives every line of a sheet that tracks identities one, so the command can name its lines. */
function identifyLines(sheet: Worksheet, extent: WorksheetExtent, idFactory: WorkbookIdFactory) {
  if (sheet.rowIds) while (sheet.rowIds.length < extent.rows) sheet.rowIds.push(idFactory('row'));
  if (sheet.columnIds)
    while (sheet.columnIds.length < extent.columns) sheet.columnIds.push(idFactory('column'));
}

/** The ids of the lines a change inserts or deletes, starting identities when the sheet has none. */
function changedLineIds(
  sheet: Worksheet,
  { change, count, extentSize }: { change: StructureChange; count: number; extentSize: number },
  idFactory: WorkbookIdFactory,
) {
  let oldIds = change.axis === 'row' ? sheet.rowIds : sheet.columnIds;
  const ids =
    change.kind === 'insert'
      ? [...(change.ids ?? Array.from({ length: count }, () => idFactory(change.axis)))]
      : (oldIds?.slice(change.index, change.index + count) ?? []);
  if (!oldIds) {
    oldIds = Array.from({ length: extentSize }, () => idFactory(change.axis));
    if (change.axis === 'row') sheet.rowIds = oldIds;
    else sheet.columnIds = oldIds;
    if (change.kind === 'delete') ids.push(...oldIds.slice(change.index, change.index + count));
  }
  return { ids, oldIds };
}

/** The authored cells a deletion removes, so undo can restore them. */
function deletedCells(
  sheet: Worksheet,
  change: StructureChange,
  count: number,
): WorkbookCellChange[] {
  return [...authoredAddresses(sheet, true)].flatMap((address) => {
    const cell = requireDefined(parseSpreadsheetAddress(address)),
      coordinate = change.axis === 'row' ? cell.y : cell.x;
    if (coordinate < change.index || coordinate >= change.index + count) return [];
    return [
      {
        address,
        rowId: sheet.rowIds?.[cell.y],
        columnId: sheet.columnIds?.[cell.x],
        ...(cell.x < (sheet.data[cell.y]?.length ?? 0) && { materializeValue: true as const }),
        before: authoredCellState(sheet, address),
        after: { value: null },
      },
    ];
  });
}

/** Cell changes besides the move itself, such as rewritten formulas, by structural mapping. */
function survivingChanges(
  previousSheet: Worksheet,
  currentSheet: Worksheet,
  {
    target,
    change,
    inverse,
  }: { target: Worksheet; change: StructureChange; inverse: StructureChange },
): WorkbookCellChange[] {
  const changes: WorkbookCellChange[] = [];
  previousSheet.data.forEach((row, y) =>
    row.forEach((value, x) => {
      if (!isString(value) || !value.trimStart().startsWith('=')) return;
      const address = formatSpreadsheetAddress(x, y);
      const destination = previousSheet.id === target.id ? moveAddress(address, change) : address;
      if (destination === null) return;
      const { x: nextX, y: nextY } = requireDefined(parseSpreadsheetAddress(destination));
      const rewritten = currentSheet.data[nextY]?.[nextX];
      if (!isString(rewritten) || rewritten === value) return;
      const inverseBaselineValue = rewriteStructureReferences(rewritten, inverse, {
        currentSheet: currentSheet.name,
        targetSheet: target.name,
      });
      changes.push({
        address: destination,
        beforeAddress: address,
        rowId: previousSheet.rowIds?.[y],
        columnId: previousSheet.columnIds?.[x],
        ...(inverseBaselineValue !== rewritten &&
          inverseBaselineValue !== value && { inverseBaselineValue }),
        before: authoredCellState(previousSheet, address),
        after: authoredCellState(currentSheet, destination),
      });
    }),
  );
  return changes;
}

/** Where a structural command applies, and who makes the ids of lines it inserts. */
export interface StructureTarget {
  sheetId: string;
  idFactory?: WorkbookIdFactory | undefined;
  /** Persist the grid's implicit viewport before editing one of its lines. */
  materialize?: boolean;
}

/** A copy of the sheet's line dimensions and ids. */
const frame = ({ minDimensions, rowIds, columnIds }: Worksheet) =>
  structuredClone({ minDimensions, rowIds, columnIds });

function linePreparation(previous: Worksheet, prepared: Worksheet): LinePreparation | undefined {
  const before = frame(previous),
    after = frame(prepared);
  return equal(before, after) ? undefined : { before, after };
}

function recordLineChange(
  { original, sheet, nextSheet }: { original: Worksheet; sheet: Worksheet; nextSheet: Worksheet },
  { change, ids, oldIds }: { change: StructureChange; ids: string[]; oldIds: string[] },
): LinesOperation {
  const { axis, kind, index, count } = change;
  const preparation = linePreparation(original, sheet);
  const operation: LinesOperation = {
    kind: 'lines',
    sheetId: sheet.id,
    axis,
    action: kind,
    index,
    count,
    ids,
    ...(preparation && { preparation }),
    ...(axis === 'row' &&
      sheet.data.length !== nextSheet.data.length && {
        dataRows: { before: sheet.data.length, after: nextSheet.data.length },
      }),
    beforeId: oldIds[index - 1],
    afterId: oldIds[kind === 'insert' ? index : index + count],
    beforeGeometry: geometryOf(sheet),
    afterGeometry: geometryOf(nextSheet),
    beforeMerges: structuredClone(sheet.mergeCells),
    afterMerges: structuredClone(nextSheet.mergeCells),
  };
  if (kind === 'delete') operation.deletedCells = deletedCells(sheet, change, count);
  return operation;
}

/** An already-outdated target can stay in place on deletion but shift on the inverse insertion. */
function removesOutdatedTarget(next: Workbook, sheetId: string, change: StructureChange) {
  return (
    change.kind === 'delete' &&
    next.suggestions?.some(
      (suggestion) =>
        suggestion.outdated &&
        suggestion.changes.some(
          (cell) => cell.sheetId === sheetId && moveAddress(cell.address, change) === null,
        ),
    )
  );
}

/** A structural operation is recorded directly, including on identical blank rows. */
export function changeWorkbookStructureWithOperations(
  workbook: Workbook,
  { sheetId, idFactory = createWorkbookEntityId, materialize = true }: StructureTarget,
  change: StructureChange,
): WorkbookCommandResult {
  const original = requireDefined(workbook.worksheets.find((sheet) => sheet.id === sheetId));
  const materialized = materialize
      ? materializeWorksheetExtent(workbook, sheetId)
      : copyWorkbook(workbook),
    sheet = requireDefined(materialized.worksheets.find((sheet) => sheet.id === sheetId));
  const extent = worksheetExtent(sheet, materialized);
  const extentSize = change.axis === 'row' ? extent.rows : extent.columns;
  const { count } = boundedChange(change, extentSize);
  if (!count) return { workbook: copyWorkbook(workbook), operations: [] };
  identifyLines(sheet, extent, idFactory);
  const { ids, oldIds } = changedLineIds(sheet, { change, count, extentSize }, idFactory);
  const actual: StructureChange = { ...change, count };
  if (change.kind === 'insert') actual.ids = ids;
  const next = changeWorkbookStructure(materialized, sheetId, actual);
  const nextSheet = requireDefined(next.worksheets.find((candidate) => candidate.id === sheetId));
  const operation = recordLineChange(
    { original, sheet, nextSheet },
    { change: actual, ids, oldIds },
  );
  // Compare surviving cells by their structural mapping, so moving a cell is not emitted as a second write.
  const operations: WorkbookOperation[] = [operation];
  const inverse = {
    ...change,
    count,
    kind: change.kind === 'insert' ? 'delete' : 'insert',
  } satisfies StructureChange;
  for (const previousSheet of materialized.worksheets) {
    const currentSheet = requireDefined(
      next.worksheets.find((candidate) => candidate.id === previousSheet.id),
    );
    const changes = survivingChanges(previousSheet, currentSheet, {
      target: nextSheet,
      change: actual,
      inverse,
    });
    if (changes.length) operations.push({ kind: 'cells', sheetId: previousSheet.id, changes });
  }
  if (
    !equal(workbook.comments, next.comments) ||
    !equal(workbook.suggestions, next.suggestions) ||
    removesOutdatedTarget(next, sheetId, actual)
  )
    operations.push(
      annotationOperation(workbook, next, createReviewReferenceMove(next, nextSheet, inverse)),
    );
  return { workbook: next, operations };
}
