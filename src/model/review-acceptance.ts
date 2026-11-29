import { writeAuthoredCellState } from './authored-cell.js';
import {
  createWorkbookEntityId,
  gridWorksheetExtent,
  type WorkbookIdFactory,
  type WorksheetExtent,
  worksheetExtent,
} from './extent.js';
import { interval } from './formula-references.js';
import { equal } from './operation-delta.js';
import type { WorkbookOperation } from './operations.js';
import { requireDefined } from './require-defined.js';
import type { SpreadsheetSuggestion, SuggestedCellChange } from './review.js';
import { parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import { boundedChange, type StructureChange } from './structure.js';
import { changeWorkbookStructureWithOperations } from './structure-operations.js';
import type { Workbook, Worksheet } from './workbook.js';

type Structure = NonNullable<SpreadsheetSuggestion['structure']>;
type Point = { x: number; y: number };

/** Threads and suggestions on sheets a structural suggestion removed become orphaned or outdated. */
function markRemovedSheets(next: Workbook) {
  const ids = new Set(next.worksheets.map((sheet) => sheet.id));
  next.comments?.forEach((thread) => {
    if (thread.scope !== 'workbook' && !ids.has(thread.sheetId ?? '')) thread.orphaned = true;
  });
  next.suggestions?.forEach((item) => {
    if (item.changes.some((cell) => !ids.has(cell.sheetId))) item.outdated = true;
  });
}

/** IDs first assigned to pre-existing lines by the proposal are part of the approved worksheet. */
function approvedLineIds(
  before: Worksheet,
  after: Worksheet,
  {
    change,
    fallback = createWorkbookEntityId,
  }: { change: StructureChange; fallback?: WorkbookIdFactory | undefined },
): WorkbookIdFactory {
  const position = { row: before.rowIds?.length ?? 0, column: before.columnIds?.length ?? 0 };
  return (axis) => {
    if (axis !== 'row' && axis !== 'column') return fallback(axis);
    const index = position[axis]++;
    const target = axis === change.axis ? interval(index, index, change)?.[0] : index;
    const ids = axis === 'row' ? after.rowIds : after.columnIds;
    return (target === undefined ? undefined : ids?.[target]) ?? fallback(axis);
  };
}

function usedViewport(extent: WorksheetExtent, after: Worksheet, change: StructureChange) {
  const size = change.axis === 'row' ? extent.rows : extent.columns;
  const end = change.index + (change.kind === 'delete' ? change.count : 0);
  const delta = change.kind === 'insert' ? change.count : -change.count;
  const [width, height] = after.minDimensions ?? [0, 0];
  return (
    end > size ||
    width > Math.max(1, extent.columns + (change.axis === 'column' ? delta : 0)) ||
    height > Math.max(1, extent.rows + (change.axis === 'row' ? delta : 0))
  );
}

/** Editor line commands can pad the initial viewport while earlier model proposals used the logical extent. */
function replayLine(next: Workbook, structure: Structure, idFactory?: WorkbookIdFactory) {
  const { sheetId, change } = requireDefined(structure.operation);
  const before = requireDefined(next.worksheets.find((sheet) => sheet.id === sheetId));
  const after = requireDefined(structure.after.find((sheet) => sheet.id === sheetId));
  const extent = worksheetExtent(before, next);
  const materialize = usedViewport(extent, after, change);
  const axis = change.axis === 'row' ? 1 : 0;
  const size = materialize
    ? gridWorksheetExtent(before, extent)[axis]
    : [extent.columns, extent.rows][axis];
  const actual = boundedChange(change, size);
  const lines = change.axis === 'row' ? after.rowIds : after.columnIds;
  const inserted =
    change.kind === 'insert' &&
    !change.ids &&
    lines?.slice(change.index, change.index + change.count);
  return changeWorkbookStructureWithOperations(
    next,
    {
      sheetId,
      materialize,
      idFactory: approvedLineIds(before, after, { change: actual, fallback: idFactory }),
    },
    inserted ? { ...change, ids: inserted } : change,
  );
}

function acceptStructure(next: Workbook, structure: Structure, idFactory?: WorkbookIdFactory) {
  if (!equal(next.worksheets, structure.before))
    throw new Error('The workbook changed since this structural suggestion.');
  if (structure.operation) return replayLine(next, structure, idFactory);
  next.worksheets = structuredClone(structure.after);
  markRemovedSheets(next);
  return { workbook: next };
}

/** Whether a cell still holds the state the suggestion saw. */
function unchanged(sheet: Worksheet | undefined, point: Point | null, change: SuggestedCellChange) {
  return (
    !!sheet &&
    !!point &&
    (sheet.data[point.y]?.[point.x] ?? null) === change.before &&
    sheet.style?.[change.address] === change.beforeStyle &&
    equal(sheet.formats?.[change.address], change.beforeFormat) &&
    equal(sheet.inputValues?.[change.address], change.beforeInputValue)
  );
}

export function writeSuggestedCell(sheet: Worksheet, change: SuggestedCellChange) {
  writeAuthoredCellState(sheet, change.address, {
    value: change.after,
    inputValue: change.afterInputValue,
    style: change.afterStyle,
    format: change.afterFormat,
    provenance: sheet.cellProvenance?.[change.address],
  });
}

/** Applies a cell suggestion only when none of its cells changed since it was made. */
function acceptCells(next: Workbook, changes: SuggestedCellChange[]): Workbook {
  for (const change of changes) {
    const sheet = next.worksheets.find((sheet) => sheet.id === change.sheetId);
    if (!unchanged(sheet, parseSpreadsheetAddress(change.address), change))
      throw new Error(
        `Cell ${change.address} changed since this suggestion. It has not been overwritten.`,
      );
  }
  for (const change of changes)
    writeSuggestedCell(
      requireDefined(next.worksheets.find((sheet) => sheet.id === change.sheetId)),
      change,
    );
  return next;
}

export function acceptSuggestion(
  next: Workbook,
  suggestion: SpreadsheetSuggestion,
  idFactory?: WorkbookIdFactory,
): { workbook: Workbook; operations?: WorkbookOperation[] } {
  if (suggestion.outdated)
    throw new Error('The suggested cells were deleted. Reject this outdated suggestion.');
  return suggestion.structure
    ? acceptStructure(next, suggestion.structure, idFactory)
    : { workbook: acceptCells(next, suggestion.changes) };
}

/** Accepted values are the suggestion author's, by provenance. */
export function recordProvenance(next: Workbook, suggestion: SpreadsheetSuggestion) {
  for (const change of suggestion.changes) {
    if (change.before === change.after && equal(change.beforeInputValue, change.afterInputValue))
      continue;
    const sheet = next.worksheets.find((sheet) => sheet.id === change.sheetId);
    if (sheet)
      (sheet.cellProvenance ??= {})[change.address] = {
        actor: { ...suggestion.author },
        source: 'human',
        at: suggestion.updatedAt ?? suggestion.createdAt,
      };
  }
}
