import type { SpreadsheetCopy } from './clipboard.js';
import { type CellSelection, normalizeSelection } from './editing.js';

/** The size of the pasted block: the whole selection when the copy tiles it, else the copy's. */
export function pasteSize(copy: SpreadsheetCopy, destination: CellSelection) {
  const sourceWidth = copy.cells.reduce((width, row) => Math.max(width, row.length), 0);
  const sourceHeight = copy.cells.length;
  if (!sourceWidth || !sourceHeight) return { sourceWidth, sourceHeight, width: 0, height: 0 };
  const selected = normalizeSelection(destination),
    selectedWidth = selected.x2 - selected.x1 + 1,
    selectedHeight = selected.y2 - selected.y1 + 1;
  const tile =
    !copy.cut &&
    selectedWidth >= sourceWidth &&
    selectedHeight >= sourceHeight &&
    selectedWidth % sourceWidth === 0 &&
    selectedHeight % sourceHeight === 0;
  return {
    sourceWidth,
    sourceHeight,
    width: tile ? selectedWidth : sourceWidth,
    height: tile ? selectedHeight : sourceHeight,
  };
}
