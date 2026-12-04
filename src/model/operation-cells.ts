import { writeAuthoredCellState } from './authored-cell.js';
import { restoreCellSlots } from './operation-cell-slots.js';
import { delta, equal, WorkbookOperationConflict } from './operation-delta.js';
import {
  type AuthoredCellState,
  authoredCellState,
  type WorkbookCellChange,
  type WorkbookOperation,
} from './operations.js';
import { requireDefined } from './require-defined.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import type { Worksheet } from './workbook.js';

type AxisIndex = ReadonlyMap<string, number> | undefined;

export function lineIndex(ids: readonly string[] | undefined): AxisIndex {
  return ids && new Map(ids.map((id, index) => [id, index]));
}

/** Where the recorded cell lands now. Stable identities win over its recorded position. */
function changeAddress(
  change: WorkbookCellChange,
  { rows, columns }: { rows: AxisIndex; columns: AxisIndex },
  sheetId: string,
): string {
  const position = requireDefined(parseSpreadsheetAddress(change.address));
  const y = change.rowId ? rows?.get(change.rowId) : position.y;
  const x = change.columnId ? columns?.get(change.columnId) : position.x;
  if (x === undefined || y === undefined)
    throw new WorkbookOperationConflict(`cells/${sheetId}/${change.address}`);
  return formatSpreadsheetAddress(x, y);
}

/** A cell's displayed input and canonical override describe a single authored value. */
const sameInput = (a: AuthoredCellState, b: AuthoredCellState) =>
  a.value === b.value && equal(a.inputValue, b.inputValue);

function mergeCell(current: AuthoredCellState, change: WorkbookCellChange, path: string) {
  const { before, after } = change;
  if (!sameInput(before, after) && !sameInput(current, before) && !sameInput(current, after))
    throw new WorkbookOperationConflict(path);
  return delta(current, change, path) as AuthoredCellState;
}

export function applyCells(
  sheet: Worksheet,
  operation: Extract<WorkbookOperation, { kind: 'cells' }>,
) {
  const indices = { rows: lineIndex(sheet.rowIds), columns: lineIndex(sheet.columnIds) };
  const restore = operation.shape && restoreCellSlots(sheet, operation.shape, indices.rows);
  for (const change of operation.changes) {
    const address = changeAddress(change, indices, sheet.id);
    const merged = mergeCell(
      authoredCellState(sheet, address),
      change,
      `cells/${sheet.id}/${address}`,
    );
    writeAuthoredCellState(sheet, address, {
      ...merged,
      materialize: change.materializeValue,
    });
  }
  restore?.();
}
