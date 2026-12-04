'use client';

import {
  type PointerEvent,
  type RefObject,
  useEffect,
  useEffectEvent,
  useLayoutEffect,
  useRef,
  useState,
} from 'react';
import { requireDefined } from '../model/require-defined.js';
import type { Worksheet } from '../model/workbook.js';
import { DEFAULT_COLUMN_WIDTH, DEFAULT_ROW_HEIGHT, gridZoomScale } from './grid-geometry.js';
import {
  applyJSpreadsheetColumnMeasure,
  applyJSpreadsheetRowMeasure,
  type JSpreadsheetColumnMeasureSnapshot,
  type JSpreadsheetRowMeasureSnapshot,
  readJSpreadsheetColumnMeasure,
  readJSpreadsheetRowMeasureSnapshot,
} from './jspreadsheet-measures.js';
import type { JSpreadsheetWorksheetInstance } from './jspreadsheet-types.js';

interface Options {
  root: RefObject<HTMLDivElement | null>;
  worksheet: Worksheet;
  getWorksheet(): JSpreadsheetWorksheetInstance | null;
  canResize: boolean;
  zoom?: number;
  onChange(worksheet: Worksheet): void;
  onGeometryChange(axis: Drag['axis']): void;
  subscribeBlur?: (callback: () => void) => () => void;
}
interface Drag {
  axis: 'row' | 'column';
  pointerId: number;
  start: number;
  scale: number;
  worksheet: JSpreadsheetWorksheetInstance;
  originals: {
    index: number;
    size: number;
    column?: JSpreadsheetColumnMeasureSnapshot;
    row?: JSpreadsheetRowMeasureSnapshot;
  }[];
}
type Header = { axis: 'row' | 'column'; index: number; element: HTMLElement };

const coordinate = (element: HTMLElement, axis: 'x' | 'y') =>
  element.hasAttribute(`data-${axis}`) ? Number(element.dataset[axis]) : null;

/** A header cell has a coordinate on its own axis and none on the other. */
function headerOf(element: HTMLElement): Header | null {
  const x = coordinate(element, 'x'),
    y = coordinate(element, 'y');
  if (element.tagName !== 'TD') return null;
  if (x !== null && x >= 0 && (y === null || y < 0)) return { axis: 'column', index: x, element };
  if (y !== null && y >= 0 && (x === null || x < 0)) return { axis: 'row', index: y, element };
  return null;
}

/** The parts of a header pointer event that a resize reads. */
export type ResizePointer = Pick<
  PointerEvent<HTMLDivElement>,
  'target' | 'button' | 'pointerId' | 'clientX' | 'clientY' | 'preventDefault' | 'stopPropagation'
>;

export function deliveredHeader(event: Pick<PointerEvent, 'target'>, root: HTMLElement | null) {
  let element = event.target instanceof HTMLElement ? event.target : null;
  if (!root || !element || !root.contains(element)) return null;
  while (element && element !== root) {
    const header = headerOf(element);
    if (header) return header;
    element = element.parentElement;
  }
  return null;
}

/** Puts the engine's measures back as they were before the drag. */
function restoreMeasures(current: Drag) {
  for (const original of current.originals) {
    if (original.column)
      applyJSpreadsheetColumnMeasure(current.worksheet, original.index, original.column);
    if (original.row) applyJSpreadsheetRowMeasure(current.worksheet, original.index, original.row);
  }
}

function releasePointer(root: HTMLDivElement | null, pointerId: number) {
  if (root?.hasPointerCapture(pointerId)) root.releasePointerCapture(pointerId);
}

/** The lines a drag resizes: the selected ones when it starts on one of them, else its own. */
function draggedLines(worksheet: JSpreadsheetWorksheetInstance, header: Header): number[] {
  const selected =
    header.axis === 'column'
      ? worksheet.getSelectedColumns?.(true)
      : worksheet.getSelectedRows?.(true);
  const indices = Array.isArray(selected)
    ? selected.map(Number).filter((index) => Number.isInteger(index) && index >= 0)
    : [];
  return indices.includes(header.index) ? indices : [header.index];
}

function originalsOf(
  options: Options,
  worksheet: JSpreadsheetWorksheetInstance,
  header: Header,
): Drag['originals'] {
  return draggedLines(worksheet, header).map((index) =>
    header.axis === 'column'
      ? {
          index,
          size: options.worksheet.columns?.[index]?.width ?? DEFAULT_COLUMN_WIDTH,
          column: readJSpreadsheetColumnMeasure(worksheet, index),
        }
      : {
          index,
          size: options.worksheet.rows?.[String(index)]?.height ?? DEFAULT_ROW_HEIGHT,
          row: readJSpreadsheetRowMeasureSnapshot(worksheet, index),
        },
  );
}

/** A drag that starts within six pixels of a header's trailing edge, else null. */
function beginDrag(event: ResizePointer, options: Options): Drag | null {
  const header = deliveredHeader(event, options.root.current),
    worksheet = options.getWorksheet();
  if (!header || !worksheet || event.button !== 0 || !options.canResize) return null;
  const rect = header.element.getBoundingClientRect(),
    edge = header.axis === 'column' ? rect.right - event.clientX : rect.bottom - event.clientY;
  if (edge < 0 || edge > 6) return null;
  event.preventDefault();
  event.stopPropagation();
  const scale = gridZoomScale(options.zoom);
  return {
    axis: header.axis,
    pointerId: event.pointerId,
    start: header.axis === 'column' ? event.clientX : event.clientY,
    scale,
    worksheet,
    originals: originalsOf(options, worksheet, header),
  };
}

const clampedSize = (size: number) => Math.max(1, Math.min(2000, size));

function dragDelta(current: Drag, event: ResizePointer) {
  const coordinate = current.axis === 'column' ? event.clientX : event.clientY;
  return (coordinate - current.start) / current.scale;
}

/** Shows the dragged sizes through the engine's measures only. */
function previewDrag(current: Drag, event: ResizePointer) {
  const delta = dragDelta(current, event);
  for (const original of current.originals) {
    const size = String(clampedSize(original.size + delta) * current.scale);
    if (current.axis === 'column')
      applyJSpreadsheetColumnMeasure(current.worksheet, original.index, {
        attributeWidth: size,
        cssWidth: `${size}px`,
      });
    else
      applyJSpreadsheetRowMeasure(current.worksheet, original.index, {
        cssHeight: `${size}px`,
        attributeHeight: size,
      });
  }
}

/** The worksheet with the dragged lines at their new sizes. */
function resizedWorksheet(worksheet: Worksheet, current: Drag, delta: number): Worksheet {
  if (current.axis === 'column') {
    const columns = [...(worksheet.columns ?? [])];
    for (const { index, size } of current.originals) {
      while (columns.length <= index) columns.push({});
      columns[index] = { ...columns[index], width: clampedSize(size + delta) };
    }
    return { ...worksheet, columns };
  }
  const rows = { ...worksheet.rows };
  for (const { index, size } of current.originals)
    rows[index] = { height: clampedSize(size + delta) };
  return { ...worksheet, rows };
}

/** Ends drags when the window blurs, resizing is turned off, the zoom changes or it unmounts. */
function useDragCancellation(
  options: Options,
  { active, drag }: { active: boolean; drag: RefObject<Drag | null> },
  cancel: (notify?: boolean) => void,
) {
  const cancelDrag = useEffectEvent(cancel);
  const { subscribeBlur, canResize, zoom } = options;
  useEffect(() => {
    if (!active) return;
    const callback = () => cancelDrag();
    if (subscribeBlur) return subscribeBlur(callback);
    window.addEventListener('blur', callback);
    return () => window.removeEventListener('blur', callback);
  }, [active, subscribeBlur]);
  useLayoutEffect(() => {
    // A drag ends as soon as resizing is turned off.
    if (!canResize) cancelDrag();
  }, [canResize]);
  useLayoutEffect(() => {
    if (drag.current && drag.current.scale !== gridZoomScale(zoom)) cancelDrag();
  }, [zoom, drag]);
  useEffect(() => () => cancelDrag(false), []);
}

/** Resize only the engine's measure channels while dragging, then publish one immutable change. */
export function useHeaderResize(options: Options) {
  const latest = useRef(options),
    drag = useRef<Drag | null>(null);
  const [active, setActive] = useState(false);
  useLayoutEffect(() => {
    latest.current = options;
  });
  function restore(current: Drag) {
    if (latest.current.getWorksheet() === current.worksheet) restoreMeasures(current);
  }
  function cancel(notify = true) {
    const current = drag.current;
    if (!current) return;
    restore(current);
    drag.current = null;
    releasePointer(latest.current.root.current, current.pointerId);
    if (notify) setActive(false);
    latest.current.onGeometryChange(current.axis);
  }
  useDragCancellation(options, { active, drag }, cancel);
  function start(event: ResizePointer): boolean {
    if (drag.current) {
      event.preventDefault();
      event.stopPropagation();
      return true;
    }
    const next = beginDrag(event, latest.current);
    if (!next) return false;
    const root = requireDefined(latest.current.root.current);
    drag.current = next;
    root.focus({ preventScroll: true });
    root.setPointerCapture(event.pointerId);
    setActive(true);
    return true;
  }
  function move(event: ResizePointer): boolean {
    const current = drag.current;
    if (!current) return false;
    event.preventDefault();
    event.stopPropagation();
    if (event.pointerId !== current.pointerId) return true;
    if (latest.current.getWorksheet() !== current.worksheet) {
      cancel();
      return true;
    }
    previewDrag(current, event);
    latest.current.onGeometryChange(current.axis);
    return true;
  }
  function finish(event: ResizePointer): boolean {
    const current = drag.current;
    if (!current) return false;
    event.preventDefault();
    event.stopPropagation();
    if (event.pointerId !== current.pointerId) return true;
    const delta = dragDelta(current, event);
    restore(current);
    drag.current = null;
    setActive(false);
    releasePointer(latest.current.root.current, current.pointerId);
    latest.current.onGeometryChange(current.axis);
    const options = latest.current;
    if (
      Math.abs(delta) < 0.01 ||
      !options.canResize ||
      options.getWorksheet() !== current.worksheet
    )
      return true;
    options.onChange(resizedWorksheet(options.worksheet, current, delta));
    return true;
  }
  function cancelPointer(pointerId: number) {
    if (drag.current?.pointerId === pointerId) cancel();
  }
  return { start, move, finish, cancel, cancelPointer, active };
}
