import type { AuthoredCellState } from './operations.js';
import { requireDefined } from './require-defined.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import type { Worksheet } from './workbook.js';

/** Sets or deletes one address of a metadata map, creating the map only for a value. */
function withEntry<T>(
  map: Record<string, T> | undefined,
  address: string,
  value: T | undefined,
): Record<string, T> | undefined {
  if (value === undefined) {
    if (map) delete map[address];
    return map;
  }
  const next = map ?? {};
  next[address] = structuredClone(value);
  return next;
}

/** A cell has authored calculation input if it has raw content or a canonical numeric value. */
export function hasAuthoredInput(sheet: Worksheet, x: number, y: number): boolean {
  const input = sheet.data[y]?.[x];
  return (
    (input !== null && input !== undefined && input !== '') ||
    sheet.inputValues?.[formatSpreadsheetAddress(x, y)] !== undefined
  );
}

/** Writes authored state without allocating data for cells that carry only presentation. */
export function writeAuthoredCellState(
  sheet: Worksheet,
  address: string,
  state: AuthoredCellState & { materialize?: boolean | undefined },
) {
  const { x, y } = requireDefined(parseSpreadsheetAddress(address));
  if (
    state.materialize ||
    state.value !== null ||
    state.inputValue !== undefined ||
    x < (sheet.data[y]?.length ?? 0)
  ) {
    while (sheet.data.length <= y) sheet.data.push([]);
    while (sheet.data[y].length <= x) sheet.data[y].push(null);
    sheet.data[y][x] = state.value;
  }
  const style = withEntry(sheet.style, address, state.style);
  if (style) sheet.style = style;
  const formats = withEntry(sheet.formats, address, state.format);
  if (formats) sheet.formats = formats;
  const inputValues = withEntry(sheet.inputValues, address, state.inputValue);
  if (inputValues) sheet.inputValues = inputValues;
  const provenance = withEntry(sheet.cellProvenance, address, state.provenance);
  if (provenance) sheet.cellProvenance = provenance;
}
