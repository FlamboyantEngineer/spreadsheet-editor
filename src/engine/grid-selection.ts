import type { CSSProperties } from 'react';
import type { CellSelection } from '../model/editing.js';
import { parseSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import type { Worksheet } from '../model/workbook.js';
import { gridCellAt } from './grid-cell.js';
import { gridBodyBounds, gridScrollableLeft } from './grid-geometry.js';
import type { JSpreadsheetWorksheetInstance } from './jspreadsheet-types.js';
import { gridRowWindow } from './row-window.js';

interface Box {
  left: number;
  top: number;
  right: number;
  bottom: number;
}
type Part = 0 | 1;
type Body = ReturnType<typeof gridBodyBounds>;
/** The cells of a selection that can be seen: its attached rows and existing columns. */
interface SelectionSpan {
  firstY: number;
  lastY: number;
  lastX: number;
  frozenCount: number;
  crossesFrozenBoundary: boolean;
}

/** Parse the worksheet's merge rectangles once for all the outlines in a frame. */
function mergedRanges(sheet: Worksheet): CellSelection[] {
  const ranges: CellSelection[] = [];
  for (const [address, [width, height]] of Object.entries(sheet.mergeCells ?? {})) {
    const start = parseSpreadsheetAddress(address);
    if (start)
      ranges.push({ x1: start.x, y1: start.y, x2: start.x + width - 1, y2: start.y + height - 1 });
  }
  return ranges;
}

/** Extend a selection through all intersected merges, including ones its new bounds reach. */
function expandMergedSelection(
  selection: CellSelection,
  merges: CellSelection[],
  frozenCount: number,
) {
  const range = {
    x1: Math.min(selection.x1, selection.x2),
    y1: Math.min(selection.y1, selection.y2),
    x2: Math.max(selection.x1, selection.x2),
    y2: Math.max(selection.y1, selection.y2),
  };
  let changed: boolean;
  let crossesFrozenBoundary = false;
  do {
    changed = false;
    for (const { x1, y1, x2, y2 } of merges) {
      if (x1 > range.x2 || y1 > range.y2 || x2 < range.x1 || y2 < range.y1) continue;
      if (x1 < frozenCount && x2 >= frozenCount) crossesFrozenBoundary = true;
      if (x1 >= range.x1 && y1 >= range.y1 && x2 <= range.x2 && y2 <= range.y2) continue;
      range.x1 = Math.min(range.x1, x1);
      range.y1 = Math.min(range.y1, y1);
      range.x2 = Math.max(range.x2, x2);
      range.y2 = Math.max(range.y2, y2);
      changed = true;
    }
  } while (changed);
  return { range, crossesFrozenBoundary };
}

/** Measures each engine cell once; a hidden cell measures as null. */
function cellRects(engine: JSpreadsheetWorksheetInstance) {
  const measured = new Map<HTMLElement, DOMRect | null>();
  return (x: number, y: number): DOMRect | null => {
    const cell = gridCellAt(engine, x, y);
    if (!cell || cell.style.display === 'none') return null;
    // A hidden cell is measured as null; a cell not yet measured reads as undefined.
    const known = measured.get(cell);
    if (known !== undefined) return known;
    const rect = cell.getBoundingClientRect(),
      visible = rect.width > 0 && rect.height > 0 ? rect : null;
    measured.set(cell, visible);
    return visible;
  };
}

const including = (box: Box | undefined, rect: DOMRect): Box =>
  box
    ? {
        left: Math.min(box.left, rect.left),
        top: Math.min(box.top, rect.top),
        right: Math.max(box.right, rect.right),
        bottom: Math.max(box.bottom, rect.bottom),
      }
    : { left: rect.left, top: rect.top, right: rect.right, bottom: rect.bottom };

function selectionSpan(
  engine: JSpreadsheetWorksheetInstance,
  sheet: Worksheet,
  { range, crossesFrozenBoundary }: ReturnType<typeof expandMergedSelection>,
): SelectionSpan {
  // Detached rows lie outside the viewport; the attached rows bound what can be seen.
  const attached = gridRowWindow(engine);
  return {
    lastY: Math.min(
      range.y2,
      (engine.records?.length ?? range.y2 + 1) - 1,
      (attached?.end ?? Infinity) - 1,
    ),
    firstY: Math.max(0, range.y1, attached?.start ?? 0),
    lastX: Math.min(range.x2, (engine.cols?.length ?? range.x2 + 1) - 1),
    frozenCount: sheet.freezeColumns ?? 0,
    crossesFrozenBoundary,
  };
}

/** The bounding box of one part of the selection: the frozen columns (0) or the rest (1). */
function partBox(
  rectAt: ReturnType<typeof cellRects>,
  { span, range }: { span: SelectionSpan; range: CellSelection },
  part: Part,
): Box | undefined {
  const { firstY, lastY, lastX, frozenCount } = span;
  const firstX = Math.max(0, range.x1, part === 1 ? frozenCount : 0),
    endX = Math.min(lastX, part === 0 ? frozenCount - 1 : lastX);
  if (endX < firstX || lastY < firstY) return undefined;
  // Each pane is rectangular unless a merged cell straddles the frozen boundary.
  const corners = span.crossesFrozenBoundary
    ? []
    : [
        [firstX, firstY],
        [endX, firstY],
        [firstX, lastY],
        [endX, lastY],
      ].map(([x, y]) => rectAt(x, y));
  if (corners.length && corners.every((rect): rect is DOMRect => rect !== null))
    return corners.reduce<Box | undefined>(including, undefined);
  let box: Box | undefined;
  for (let y = firstY; y <= lastY; y++)
    for (let x = firstX; x <= endX; x++) {
      const rect = rectAt(x, y);
      if (rect) box = including(box, rect);
    }
  return box;
}

/** Geometry shared by all outlines in one frame. */
export function gridSelectionGeometry(
  engine: JSpreadsheetWorksheetInstance,
  body: Body,
  sheet: Worksheet,
) {
  return {
    body,
    lefts: [body.left, gridScrollableLeft(engine, body.left, sheet.freezeColumns ?? 0)],
    rectAt: cellRects(engine),
    merges: mergedRanges(sheet),
  };
}

/** One outline fragment, without a stroke on an edge that is clipped or meets the other part. */
function fragment(
  box: Box,
  { body, left: coveredLeft, joined }: { body: Body; left: number; joined: [boolean, boolean] },
): CSSProperties | undefined {
  const { origin } = body;
  const left = Math.max(box.left, origin.left, coveredLeft),
    right = Math.min(box.right, body.right),
    top = Math.max(box.top, origin.top, body.top),
    bottom = Math.min(box.bottom, body.bottom);
  if (right <= left || bottom <= top) return undefined;
  return {
    position: 'absolute' as const,
    pointerEvents: 'none' as const,
    boxSizing: 'border-box' as const,
    left: left - origin.left,
    top: top - origin.top,
    width: right - left,
    height: bottom - top,
    // React leaves an undefined style property unset: those edges keep their stroke.
    borderLeftWidth: left > box.left + 0.1 || joined[0] ? 0 : undefined,
    borderRightWidth: right < box.right - 0.1 || joined[1] ? 0 : undefined,
    borderTopWidth: top > box.top + 0.1 ? 0 : undefined,
    borderBottomWidth: bottom < box.bottom - 0.1 ? 0 : undefined,
  };
}

/** CSS-pixel outline fragments, clipped behind headers and frozen cells.
 * Clipped edges carry no stroke: scrolling must not invent a selection edge.
 */
export function measureGridSelection(
  engine: JSpreadsheetWorksheetInstance,
  {
    sheet,
    selection,
    geometry,
  }: {
    sheet: Worksheet;
    selection: CellSelection;
    geometry?: ReturnType<typeof gridSelectionGeometry>;
  },
  viewport: HTMLElement,
): CSSProperties[] {
  const { body, lefts, rectAt, merges } =
    geometry ?? gridSelectionGeometry(engine, gridBodyBounds(engine, viewport), sheet);
  const expanded = expandMergedSelection(selection, merges, sheet.freezeColumns ?? 0);
  const span = selectionSpan(engine, sheet, expanded);
  const boxes = ([0, 1] as const).map((part) =>
    partBox(rectAt, { span, range: expanded.range }, part),
  );
  return boxes.flatMap((box, index) => {
    if (!box) return [];
    const joined: [boolean, boolean] = [index === 1 && !!boxes[0], index === 0 && !!boxes[1]];
    return fragment(box, { body, left: lefts[index], joined }) ?? [];
  });
}
