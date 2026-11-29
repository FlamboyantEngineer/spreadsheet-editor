import { equal } from './operation-delta.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import type { CellProvenance, Workbook, Worksheet } from './workbook.js';

function changedInputs(previous: Worksheet | undefined, sheet: Worksheet): Set<string> {
  const inputs = new Set<string>();
  if (sheet.inputValues !== previous?.inputValues)
    for (const address of [
      ...Object.keys(previous?.inputValues ?? {}),
      ...Object.keys(sheet.inputValues ?? {}),
    ])
      if (!equal(previous?.inputValues?.[address], sheet.inputValues?.[address]))
        inputs.add(address);
  return inputs;
}

function* changedValues(previous: Worksheet | undefined, sheet: Worksheet): Iterable<string> {
  const inputs = changedInputs(previous, sheet);
  for (const [y, row] of sheet.data.entries()) {
    const before = previous?.data[y];
    if (row === before) continue;
    for (const [x, value] of row.entries())
      if ((before?.[x] ?? null) !== (value ?? null)) {
        const address = formatSpreadsheetAddress(x, y);
        inputs.delete(address);
        yield address;
      }
  }
  yield* inputs;
}

function changedTargets(
  previous: Worksheet | undefined,
  sheet: Worksheet,
  addresses: Iterable<string>,
) {
  return [...addresses].filter((address) => {
    const cell = parseSpreadsheetAddress(address);
    return (
      cell &&
      ((previous?.data[cell.y]?.[cell.x] ?? null) !== (sheet.data[cell.y]?.[cell.x] ?? null) ||
        !equal(previous?.inputValues?.[address], sheet.inputValues?.[address]))
    );
  });
}

export function attributeCellChanges(
  before: Workbook,
  after: Workbook,
  {
    targets,
    ...entry
  }: CellProvenance & { targets?: ReadonlyMap<string, Iterable<string>> | undefined },
): Workbook {
  let changed = false;
  const worksheets = after.worksheets.map((sheet) => {
    const previous = before.worksheets.find((value) => value.id === sheet.id);
    if (sheet === previous) return sheet;
    const addresses = targets
      ? changedTargets(previous, sheet, targets.get(sheet.id) ?? [])
      : changedValues(previous, sheet);
    let cellProvenance: Worksheet['cellProvenance'];
    for (const address of addresses) {
      cellProvenance ??= { ...sheet.cellProvenance };
      cellProvenance[address] = structuredClone(entry);
    }
    if (!cellProvenance) return sheet;
    changed = true;
    return { ...sheet, cellProvenance };
  });
  return changed ? { ...after, worksheets } : after;
}
