import {
  calculationCellKey,
  type ExternalCalculationSnapshot,
} from '../calculation/publication.js';
import { createDocumentInsertion } from '../document/insertion.js';
import { createDocumentTable } from '../document/table-capture.js';
import { hasAuthoredInput } from '../model/authored-cell.js';
import { selectionAddress } from '../model/editing.js';
import { assertWorkbook, copyWorkbook, type Workbook, type Worksheet } from '../model/workbook.js';
import type { EditorCore } from './editor-core.js';
import { replaceWorkbookChange } from './editor-transactions.js';

/** Checks an authored value through the publication and an empty cell through its status. */
export function documentCellReady(
  sheet: Worksheet,
  calculation: EditorCore['display']['calculation'],
  states: ExternalCalculationSnapshot['cellStates'],
) {
  return (x: number, y: number) => {
    const key = calculationCellKey(sheet.id, x, y);
    return (
      calculation.readyCells.has(key) ||
      (!hasAuthoredInput(sheet, x, y) && (states?.[key] ?? calculation.status) === 'ready')
    );
  };
}

/** Captures the canonical publication and checks each source cell as it is projected. */
function insertTable({ props, workbook, sheet, selection, display }: EditorCore) {
  const { calculation } = display;
  if (!calculation.result || display.draftCell)
    throw new Error('A document table needs current calculation results.');
  const cellStates =
    props.calculation?.mode === 'external' ? props.calculation.snapshot?.cellStates : undefined;
  const ready = documentCellReady(sheet, calculation, cellStates);
  return createDocumentTable(workbook, calculation.result, {
    sheetId: sheet.id,
    range: selectionAddress(selection),
    display: props.display,
    assertReady(x, y) {
      if (!ready(x, y)) throw new Error('Every inserted cell must have a current ready result.');
    },
  });
}

/** Hands the selection to the host's document as a table or a live spreadsheet. */
export function insertSelection(core: EditorCore, kind: 'table' | 'spreadsheet') {
  const { props, workbook, sheet, selection } = core;
  props.onInsert?.(
    kind === 'table'
      ? insertTable(core)
      : createDocumentInsertion(workbook, null, {
          mode: kind,
          sheetId: sheet.id,
          range: selectionAddress(selection),
        }),
  );
}

/** Asks the host to refresh formula data, then recalculates. */
export async function refreshData(core: EditorCore, selected = false) {
  const { props, sheet, selection } = core;
  if (!core.canEdit || !props.onRefresh) return;
  await props.onRefresh(
    selected ? { sheetId: sheet.id, range: selectionAddress(selection) } : undefined,
  );
  if (core.live.current.canEdit) core.setRefreshVersion((version) => version + 1);
}

/** Replaces the workbook with one the host imported, unless it changed meanwhile. */
export async function importExcel(core: EditorCore) {
  const { props } = core;
  if (!core.canEdit || !props.onImportXlsx || props.features?.import === false) return;
  const draft = core.draftRef.current;
  const nativeDraft = core.nativeDraftRef.current;
  const imported = await props.onImportXlsx();
  if (!imported) return;
  const current = core.live.current;
  if (
    !core.alive.current ||
    !current.canEdit ||
    current.props.features?.import === false ||
    current.actorId !== core.actor.id
  )
    return;
  if (
    core.latestWorkbook.current !== core.workbook ||
    core.draftRef.current !== draft ||
    core.nativeDraftRef.current !== nativeDraft
  )
    throw new Error('The workbook changed while importing. Try again.');
  assertWorkbook(imported);
  replaceWorkbookChange(core, imported, { label: 'Import Excel workbook', reason: 'import' });
}

/** Whether every authored cell of `workbook` has a ready result. */
function allReady(workbook: Workbook, readyCells: ReadonlySet<string>) {
  return workbook.worksheets.every((target) =>
    target.data.every((row, y) =>
      row.every(
        (_input, x) =>
          !hasAuthoredInput(target, x, y) || readyCells.has(calculationCellKey(target.id, x, y)),
      ),
    ),
  );
}

/** Hands the workbook and its current results to the host's Excel export. */
export async function exportExcel(core: EditorCore) {
  const { props, workbook, display } = core;
  const { calculation } = display;
  if (!props.onExportXlsx || !calculation.result || display.draftCell) return;
  if (!allReady(workbook, calculation.readyCells))
    throw new Error('Excel export requires current ready results for every authored cell.');
  await props.onExportXlsx(copyWorkbook(workbook), structuredClone(calculation.result));
}
