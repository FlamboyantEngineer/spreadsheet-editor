import { authoredCellState } from './cell-operations.js';
import { equal, sheetOf, WorkbookOperationConflict } from './operation-delta.js';
import type { AuthoredCellState, WorkbookChangeContext, WorkbookOperation } from './operations.js';
import { requireDefined } from './require-defined.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import type { Workbook, Worksheet } from './workbook.js';

type Axis = 'row' | 'column';
type LineOperation = Extract<WorkbookOperation, { kind: 'lines' }>;

interface LineContent {
  cells: Record<string, AuthoredCellState>;
  geometry: unknown;
  merges: unknown[];
}

/** Index targeted lines once, then visit their authored values and merge coverage. */
function lineContents(source: Worksheet, { axis, ids, preparation }: LineOperation) {
  const sheet = {
    ...source,
    rowIds: source.rowIds ?? preparation?.after.rowIds,
    columnIds: source.columnIds ?? preparation?.after.columnIds,
  };
  const wanted = new Set(ids);
  const lines = axis === 'row' ? sheet.rowIds : sheet.columnIds;
  const byId = new Map<string, LineContent>();
  const byPosition = new Map<number, LineContent>();
  lines?.forEach((id, index) => {
    if (!wanted.has(id)) return;
    const geometry = axis === 'row' ? sheet.rows?.[String(index)] : sheet.columns?.[index];
    const content = { cells: {}, geometry, merges: [] };
    byId.set(id, content);
    byPosition.set(index, content);
  });
  collectCells(sheet, axis, byPosition);
  collectMerges(sheet, axis, byPosition);
  return byId;
}

function collectCells(sheet: Worksheet, axis: Axis, lines: ReadonlyMap<number, LineContent>) {
  const addresses = new Set<string>();
  sheet.data.forEach((row, y) => {
    if (axis === 'row' && !lines.has(y)) return;
    row.forEach((value, x) => {
      if (value !== null && (axis === 'row' || lines.has(x)))
        addresses.add(formatSpreadsheetAddress(x, y));
    });
  });
  for (const map of [sheet.style, sheet.formats, sheet.inputValues, sheet.cellProvenance])
    for (const address of Object.keys(map ?? {})) addresses.add(address);
  for (const address of addresses) {
    const { x, y } = requireDefined(parseSpreadsheetAddress(address));
    const content = lines.get(axis === 'row' ? y : x);
    if (!content) continue;
    const row = sheet.rowIds?.[y] ?? y,
      column = sheet.columnIds?.[x] ?? x;
    content.cells[JSON.stringify([row, column])] = authoredCellState(sheet, address);
  }
}

/** Find the first targeted line at or beyond a merge's leading edge. */
function firstCoveredLine(positions: number[], start: number) {
  let lower = 0,
    upper = positions.length;
  while (lower < upper) {
    const middle = Math.floor((lower + upper) / 2);
    if (positions[middle] < start) lower = middle + 1;
    else upper = middle;
  }
  return lower;
}

function collectMerges(sheet: Worksheet, axis: Axis, lines: ReadonlyMap<number, LineContent>) {
  const positions = [...lines.keys()]; // lineContents inserts entries in worksheet order.
  for (const [address, [width, height]] of Object.entries(sheet.mergeCells ?? {})) {
    const { x, y } = requireDefined(parseSpreadsheetAddress(address));
    const begin = axis === 'row' ? y : x;
    const end = begin + (axis === 'row' ? height : width);
    const first = firstCoveredLine(positions, begin);
    if (first === positions.length || positions[first] >= end) continue;
    const coverage = [
      sheet.rowIds?.slice(y, y + height) ?? [y, height],
      sheet.columnIds?.slice(x, x + width) ?? [x, width],
    ];
    for (let i = first; i < positions.length && positions[i] < end; i++)
      requireDefined(lines.get(positions[i])).merges.push(coverage);
  }
  for (const content of lines.values())
    content.merges.sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b)));
}

/** A deleted line someone changed since the baseline is rejected without mutation. */
export function checkDeletedLines(current: Workbook, transaction: WorkbookChangeContext) {
  if (current === transaction.baseline) return;
  const added = new Set<string>();
  for (const operation of transaction.operations) {
    if (operation.kind === 'sheet-add') added.add(operation.sheet.id);
    if (operation.kind === 'sheet-delete') added.delete(operation.sheet.id);
    if (operation.kind !== 'lines' || operation.action !== 'delete' || added.has(operation.sheetId))
      continue;
    const previous = sheetOf(transaction.baseline, operation.sheetId);
    const latest = sheetOf(current, operation.sheetId);
    if (previous === latest || equal(previous, latest)) continue;
    const priorLines = lineContents(previous, operation);
    for (const [id, content] of lineContents(latest, operation))
      if (!equal(priorLines.get(id), content))
        throw new WorkbookOperationConflict(`modified-line/${id}`);
  }
}
