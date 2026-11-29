import type { CellSelection } from '../model/editing.js';
import type { Workbook } from '../model/workbook.js';

/** Formula input stays bound to its cell across navigation and host calls between renders. */
export type CellDraft = { sheetId: string; x: number; y: number; text: string };

export function draftAt(
  draft: CellDraft | null,
  sheetId: string,
  { x1, y1 }: CellSelection,
): CellDraft | null {
  return draft?.sheetId === sheetId && draft.x === x1 && draft.y === y1 ? draft : null;
}

export function changedDraft(workbook: Workbook, draft: CellDraft | null): draft is CellDraft {
  if (!draft) return false;
  const sheet = workbook.worksheets.find((value) => value.id === draft.sheetId);
  return !!sheet && draft.text !== String(sheet.data[draft.y]?.[draft.x] ?? '');
}
