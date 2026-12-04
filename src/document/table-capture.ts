import { formatWorksheetCell } from '../calculation/cell-format.js';
import type { CalculationResult } from '../calculation/evaluator.js';
import type { DisplayOptions } from '../calculation/format.js';
import { ownEntry } from '../model/own-entry.js';
import { requireDefined } from '../model/require-defined.js';
import {
  formatSpreadsheetAddress,
  parseSpreadsheetAddress,
  parseSpreadsheetRange,
  type SpreadsheetRange,
} from '../model/spreadsheet-addressing.js';
import type { Workbook, Worksheet } from '../model/workbook.js';

export interface DocumentTableCell {
  text: string;
  colspan: number;
  rowspan: number;
}
export interface DocumentTableInsertion {
  kind: 'table';
  schemaVersion: 1;
  sheetId: string;
  range: string;
  /** Calculated text cells; the document editor's `tableFromRows` turns them into its table. */
  rows: DocumentTableCell[][];
  html: string;
}

interface DocumentRangeOptions {
  sheetId?: string;
  range?: string;
}

interface TableCaptureOptions extends DocumentRangeOptions {
  display?: DisplayOptions;
  assertReady?: (x: number, y: number) => void;
}

interface MergeCell {
  x: number;
  y: number;
  colspan: number;
  rowspan: number;
}

const maxColumns = 16_384;
const maxRows = 1_048_576;
const maxTableCells = 50_000;
const htmlEntities = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  '\r': '&#13;',
  "'": '&#39;',
} satisfies Readonly<Record<string, string>>;

function escapeHtml(value: string): string {
  return value.replaceAll(
    /[&<>"'\r]/g,
    (character) => ownEntry(htmlEntities, character) ?? character,
  );
}

function dataRange(sheet: Worksheet): string {
  const width = sheet.data.reduce((widest, row) => Math.max(widest, row.length), 1);
  return `A1:${formatSpreadsheetAddress(width - 1, Math.max(1, sheet.data.length) - 1)}`;
}

function insertionRange(sheet: Worksheet, address: string | undefined): SpreadsheetRange | null {
  const range = parseSpreadsheetRange(address ?? dataRange(sheet));
  if (
    !range ||
    range.end.x >= maxColumns ||
    range.end.y >= maxRows ||
    (range.end.x - range.start.x + 1) * (range.end.y - range.start.y + 1) > maxTableCells
  )
    return null;
  return range;
}

/** Finds the worksheet and checks only the requested range when one was supplied. */
export function resolveDocumentSelection(
  workbook: Workbook,
  { sheetId = workbook.worksheets[0].id, range }: DocumentRangeOptions,
) {
  const sheetIndex = workbook.worksheets.findIndex((sheet) => sheet.id === sheetId);
  if (sheetIndex < 0) throw new RangeError('Unknown worksheet.');
  const sheet = workbook.worksheets[sheetIndex];
  const selected = insertionRange(sheet, range);
  if (!selected) throw new RangeError('Invalid insertion range.');
  return { sheet, sheetIndex, range: selected };
}

/** A clipped merge starts at its first included cell and still displays its original anchor. */
function clipMerge(
  range: SpreadsheetRange,
  [address, [colspan, rowspan]]: [string, [number, number]],
) {
  const { x, y } = requireDefined(parseSpreadsheetAddress(address));
  const left = Math.max(x, range.start.x),
    top = Math.max(y, range.start.y),
    right = Math.min(x + colspan - 1, range.end.x),
    bottom = Math.min(y + rowspan - 1, range.end.y);
  if (left > right || top > bottom) return null;
  return {
    left,
    top,
    right,
    bottom,
    anchor: { x, y, colspan: right - left + 1, rowspan: bottom - top + 1 },
  };
}

/** Iterates the actual value sources of each projected row, including clipped merge anchors. */
function tableSources(sheet: Worksheet, range: SpreadsheetRange) {
  const width = range.end.x - range.start.x + 1;
  const offset = (x: number, y: number) => (y - range.start.y) * width + x - range.start.x;
  const anchors: MergeCell[] = [];
  // Zero is an ordinary cell, -1 is covered, and positive entries index the anchors.
  let layout: Int32Array | undefined;
  for (const entry of Object.entries(sheet.mergeCells ?? {})) {
    const merge = clipMerge(range, entry);
    if (!merge) continue;
    layout ??= new Int32Array(width * (range.end.y - range.start.y + 1));
    const { left, top, right, bottom, anchor } = merge;
    const first = offset(left, top);
    if (layout[first] !== -1) layout[first] = anchors.push(anchor);
    for (let row = top; row <= bottom; row++) {
      const coveredStart = row === top ? left + 1 : left;
      layout.fill(-1, offset(coveredStart, row), offset(right, row) + 1);
    }
  }
  return function* rowSources(y: number) {
    for (let x = range.start.x; x <= range.end.x; x++) {
      const entry = layout?.[offset(x, y)] ?? 0;
      if (entry >= 0) yield entry ? anchors[entry - 1] : { x, y, colspan: 1, rowspan: 1 };
    }
  };
}

/** Whether every source value used in this table selection is ready. */
export function isDocumentTableReady(
  sheet: Worksheet,
  address: string,
  ready: (x: number, y: number) => boolean,
) {
  const range = insertionRange(sheet, address);
  if (!range) return false;
  const rowSources = tableSources(sheet, range);
  for (let y = range.start.y; y <= range.end.y; y++)
    for (const cell of rowSources(y)) if (!ready(cell.x, cell.y)) return false;
  return true;
}

function tableRows(
  sheet: Worksheet,
  values: CalculationResult['worksheets'][number]['values'],
  {
    range,
    display,
    assertReady,
  }: Pick<TableCaptureOptions, 'display' | 'assertReady'> & {
    range: SpreadsheetRange;
  },
): DocumentTableCell[][] {
  const rowSources = tableSources(sheet, range);
  const rows: DocumentTableCell[][] = [];
  for (let y = range.start.y; y <= range.end.y; y++) {
    const row: DocumentTableCell[] = [];
    for (const { x: sourceX, y: sourceY, colspan, rowspan } of rowSources(y)) {
      assertReady?.(sourceX, sourceY);
      const format = sheet.formats?.[formatSpreadsheetAddress(sourceX, sourceY)];
      row.push({
        text: formatWorksheetCell(values[sourceY]?.[sourceX] ?? null, format, display),
        colspan,
        rowspan,
      });
    }
    rows.push(row);
  }
  return rows;
}

const tableHtml = (rows: DocumentTableCell[][]) =>
  `<table style="white-space: pre-wrap"><tbody>${rows.map((row) => `<tr>${row.map((cell) => `<td colspan="${cell.colspan}" rowspan="${cell.rowspan}">${escapeHtml(cell.text)}</td>`).join('')}</tr>`).join('')}</tbody></table>`;

/** Projects a validated workbook and its matching result without copying either input. */
export function createDocumentTable(
  workbook: Workbook,
  result: CalculationResult,
  options: TableCaptureOptions,
): DocumentTableInsertion {
  const { sheet, sheetIndex, range } = resolveDocumentSelection(workbook, options);
  const rows = tableRows(sheet, result.worksheets[sheetIndex].values, {
    range,
    display: options.display,
    assertReady: options.assertReady,
  });
  return {
    kind: 'table',
    schemaVersion: 1,
    sheetId: sheet.id,
    range: range.address,
    rows,
    html: tableHtml(rows),
  };
}
