import type {
  JSpreadsheetHostHandle,
  JSpreadsheetInstance,
  JSpreadsheetSpreadsheetInstance,
  JSpreadsheetWorksheetInstance,
} from './jspreadsheet-types.js';

/** Whether the wrapper handed over its root spreadsheet, the only instance that lists worksheets. */
function isSpreadsheetRoot(
  instance: JSpreadsheetSpreadsheetInstance | JSpreadsheetWorksheetInstance,
): instance is JSpreadsheetSpreadsheetInstance {
  return 'worksheets' in instance;
}

/** The worksheets of whatever instance the vendor wrapper exposes. */
export function mountedWorksheets(
  instance: JSpreadsheetInstance | null | undefined,
): JSpreadsheetWorksheetInstance[] {
  if (!instance) return [];
  if (Array.isArray(instance)) return instance;
  return isSpreadsheetRoot(instance) ? (instance.worksheets ?? []) : [instance];
}

/** Each grid mounts a single worksheet. */
export function gridWorksheet(
  handle: JSpreadsheetHostHandle | null,
): JSpreadsheetWorksheetInstance | null {
  return mountedWorksheets(handle?.getInstance())[0] ?? null;
}

/** CE's coordinate getter throws when a record is not in the mounted worksheet. */
export function gridCellAt(
  engine: JSpreadsheetWorksheetInstance | null | undefined,
  x: number,
  y: number,
): HTMLTableCellElement | null {
  if (!Number.isSafeInteger(x) || x < 0 || !Number.isSafeInteger(y) || y < 0) return null;
  const cell = engine?.records
    ? engine.records[y]?.[x]?.element
    : engine?.getCellFromCoords?.(x, y);
  return cell instanceof HTMLTableCellElement && cell.tagName === 'TD' ? cell : null;
}

/** The physical cell for an authored coordinate. CE aliases every covered record to its merge anchor. */
export function gridDataCellAt(engine: JSpreadsheetWorksheetInstance, x: number, y: number) {
  const cell = gridCellAt(engine, x, y);
  if (!cell?.hasAttribute('data-merged')) return cell;
  const row = engine.rows?.[y]?.element;
  return row instanceof HTMLTableRowElement ? (row.cells[x + 1] ?? null) : cell;
}
