import type { AuthoredCellState } from './operations.js';
import { requireDefined } from './require-defined.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import type { Worksheet } from './workbook.js';

const metadataFields = [
  ['style', 'style'],
  ['formats', 'format'],
  ['inputValues', 'inputValue'],
  ['cellProvenance', 'provenance'],
] as const;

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
  for (const [field, key] of metadataFields) {
    const value = state[key];
    if (value === undefined) delete sheet[field]?.[address];
    // SAFETY: metadataFields pairs each sheet map with the state field that holds its value type.
    else ((sheet[field] ??= {}) as Record<string, unknown>)[address] = structuredClone(value);
  }
}
