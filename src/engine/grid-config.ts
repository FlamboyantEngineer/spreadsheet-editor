'use client';

import { useMemo } from 'react';
import { writeCells } from '../model/editing.js';
import { gridWorksheetExtent } from '../model/extent.js';
import { selectionLock } from '../model/presence.js';
import { formatSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import { type CellInput, createWorkbook } from '../model/workbook.js';
import { isCellInput } from '../model/workbook-validation.js';
import type { GridContext, WorkbookGridProps } from './grid-context.js';
import type { JSpreadsheetWorksheetInstance } from './jspreadsheet-types.js';
import { nativeFillChanges } from './native-fill.js';
import { captureWorksheetCellChanges, type GridCellChange } from './worksheet-data.js';

type ConfigContext = Pick<
  GridContext,
  'latest' | 'handledNativeChange' | 'suppress' | 'inCell' | 'applied' | 'setRevision'
>;

/** Whether an engine change may become a workbook change now. */
function capturing({ latest, suppress }: ConfigContext): boolean {
  const current = latest.current;
  return !(suppress.current || current.readOnly || (current.reviewMode && !current.onReviewChange));
}

/** Surface a preflight error that interrupted an engine command. */
function reportCaptureError(current: WorkbookGridProps, cause: unknown) {
  if (current.onError) current.onError(cause);
  else
    current.onBlockedAction?.(
      cause instanceof Error ? cause.message : 'The cell changes could not be applied.',
    );
}

function capture(
  context: ConfigContext,
  engine: JSpreadsheetWorksheetInstance,
  changes: readonly GridCellChange[],
) {
  if (context.handledNativeChange.current) {
    context.handledNativeChange.current = false;
    return;
  }
  if (!capturing(context)) return;
  const current = context.latest.current;
  try {
    const authored = nativeFillChanges(engine, current.worksheet, changes);
    const next = captureWorksheetCellChanges(current.worksheet, authored, current.idFactory);
    if (next === current.worksheet) {
      // A destination can already equal its source while CE paints a lossy copy.
      if (!authored.some((change, i) => change.value !== changes[i].value)) return;
    } else {
      const accepted = current.onChange(next, {
        kind: 'cells',
        addresses: changes.map(({ x, y }) => formatSpreadsheetAddress(Number(x), Number(y))),
      });
      if (accepted !== false) return;
    }
  } catch (error) {
    reportCaptureError(current, error);
  }
  // CE already painted the batch. Restore every destination after refusal.
  context.applied.current = null;
  context.setRevision((value) => value + 1);
}

/** Sends cell values to the host's review, or writes them to the worksheet. */
function propose(context: ConfigContext, values: CellInput[][], at: { x: number; y: number }) {
  const latest = context.latest.current;
  if (latest.onReviewChange) {
    latest.onReviewChange(values, at.x, at.y);
    return;
  }
  const current = latest.worksheet,
    workbook = createWorkbook();
  workbook.worksheets = [structuredClone(current)];
  latest.onChange(
    writeCells(workbook, values, {
      sheetId: current.id,
      x: Number(at.x),
      y: Number(at.y),
      idFactory: latest.idFactory,
    }).worksheets[0],
    { kind: 'cells' },
  );
}

const authoredAt = (current: WorkbookGridProps, x: number, y: number) =>
  current.worksheet.data[Number(y)]?.[Number(x)];

/** The peer whose edit lock covers a cell, if one does. */
function lockedBy(current: WorkbookGridProps, x: number, y: number) {
  return selectionLock(
    { schemaVersion: 1, worksheets: [current.worksheet] },
    {
      sheetId: current.worksheet.id,
      selection: { x1: Number(x), x2: Number(x), y1: Number(y), y2: Number(y) },
    },
    current.collaborators ?? [],
  );
}

/**
 * An edit in the cell's own editor: unchanged text keeps its typed value, and in review the
 * host gets the edit before CE mutates the cell or discards its editor.
 */
function editedValue(
  context: ConfigContext,
  { x, y, value }: { x: number; y: number; value: CellInput },
): CellInput | undefined {
  const current = context.latest.current;
  const authored = authoredAt(current, x, y);
  if (context.inCell.current && String(authored ?? '') === String(value ?? '')) {
    // Text inputs stringify typed primitives. Finishing an unchanged edit
    // must preserve its logical/number type and any canonical input value.
    context.handledNativeChange.current = true;
    return authored ?? '';
  }
  if (!context.inCell.current || (!current.reviewMode && !current.onReviewChange)) return undefined;
  // Host preflight runs before CE mutates the cell or discards its editor.
  // A synchronous rejection therefore retains the exact active native draft.
  propose(context, [[value]], { x: Number(x), y: Number(y) });
  context.handledNativeChange.current = true;
  const after = context.latest.current;
  return after.reviewMode ? (authoredAt(after, x, y) ?? '') : undefined;
}

/**
 * The engine's `onbeforechange`: the value to write instead, or undefined to let the engine
 * write it. Vendor arguments: (worksheet, cell, x, y, value).
 */
function beforeChange(
  context: ConfigContext,
  [, , column, row, written]: readonly unknown[],
): CellInput | undefined {
  // The engine passes numeric coordinates and the text or value its editor produced.
  const x = Number(column),
    y = Number(row);
  const current = context.latest.current;
  if (current.readOnly) return authoredAt(current, x, y) ?? '';
  if (context.suppress.current) return undefined;
  // A native fill's destinations reach workbook lock preflight as one change.
  const locked = context.inCell.current && lockedBy(current, x, y);
  if (locked) {
    current.onBlockedAction?.(`${locked.name} is editing this cell.`);
    return authoredAt(current, x, y) ?? '';
  }
  return editedValue(context, { x, y, value: isCellInput(written) ? written : null });
}

/** The worksheet the engine mounts with; later changes reach it through the sync effects. */
function mountedWorksheet(props: WorkbookGridProps) {
  const { worksheet } = props;
  return {
    worksheetName: worksheet.name,
    data: worksheet.data.map((row) => [...row]),
    columns: worksheet.columns?.map((column) => ({ ...column, type: 'text' })),
    mergeCells: structuredClone(worksheet.mergeCells ?? {}),
    style: { ...worksheet.style },
    minDimensions: gridWorksheetExtent(worksheet, props.logicalExtent),
    columnResize: false,
    rowResize: false,
    rows: structuredClone(worksheet.rows ?? {}),
    freezeColumns: worksheet.freezeColumns ?? 0,
    editable: !props.readOnly,
    // React commands move every affected formula and review anchor together.
    allowInsertRow: false,
    allowDeleteRow: false,
    allowInsertColumn: false,
    allowDeleteColumn: false,
    tableOverflow: true,
    // The engine attaches only its first rows; the row window takes over once mounted.
    lazyLoading: true,
    tableWidth: '100%',
    tableHeight: '400px',
  };
}

/** The engine's configuration, made once for the grid's life. */
export function useGridConfig(context: ConfigContext, props: WorkbookGridProps) {
  return useMemo(
    () => ({
      about: false,
      toolbar: false,
      tabs: false,
      allowExport: false,
      parseFormulas: false,
      contextMenu: () => false,
      onbeforechange: (...args: unknown[]) => beforeChange(context, args),
      onbeforepaste: () => false,
      worksheets: [mountedWorksheet(props)],
      onafterchanges: (engine: JSpreadsheetWorksheetInstance, changes: GridCellChange[]) =>
        capture(context, engine, changes),
      // Canonical React history includes cell data, formatting and review state.
      onundo: () => false,
      onredo: () => false,
    }),
    // eslint-disable-next-line react-hooks/exhaustive-deps -- the engine is configured once; later props reach it through latest and the sync effects
    [],
  );
}
