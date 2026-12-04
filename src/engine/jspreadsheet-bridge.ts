import { jspreadsheet } from '@jspreadsheet-ce/react';
import type JSpreadsheetCore from 'jspreadsheet-ce';
import { isBoolean, isNumber, isObject, isString } from '../model/decoding.js';
import type {
  JSpreadsheetAnchorRect,
  JSpreadsheetCellCoords,
  JSpreadsheetCellValue,
  JSpreadsheetConfig,
  JSpreadsheetInstance,
  JSpreadsheetSelectionRange,
  JSpreadsheetSpreadsheetInstance,
  JSpreadsheetVendorCallback,
  JSpreadsheetWorksheetInstance,
} from './jspreadsheet-types.js';

/**
 * Options forwarded to `createBridgedConfig`. It wires the jspreadsheet-level
 * callbacks (`onchange`, `onselection`, `oneditionstart`, `oneditionend`,
 * `contextMenu`, `oncomments`) to the host's typed dispatchers.
 */
export interface JspreadsheetBridgeOptions {
  readonly config: JSpreadsheetConfig;
  readonly dispatchSelectionChange: (range: JSpreadsheetSelectionRange) => void;
  readonly dispatchEditStart: (row: number, col: number) => void;
  readonly dispatchEditEnd: (
    row: number,
    col: number,
    committedValue: JSpreadsheetCellValue,
  ) => void;
  readonly dispatchContextMenuRequest: (
    coords: JSpreadsheetCellCoords,
    rect: JSpreadsheetAnchorRect,
  ) => void;
  readonly dispatchCellCommentRequest: (
    coords: JSpreadsheetCellCoords,
    rect: JSpreadsheetAnchorRect,
  ) => void;
}

/** An event target that can report where it is drawn, as elements do. */
function hasBoundingRect<T>(value: T): value is T & { getBoundingClientRect(): DOMRect } {
  return (
    isObject(value) &&
    'getBoundingClientRect' in value &&
    typeof value.getBoundingClientRect === 'function'
  );
}

function rectFromElement<T>(target: T): JSpreadsheetAnchorRect {
  if (!hasBoundingRect(target))
    return { top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 };
  const rect = target.getBoundingClientRect();
  return {
    top: rect.top,
    left: rect.left,
    right: rect.right,
    bottom: rect.bottom,
    width: rect.width,
    height: rect.height,
  };
}

/** A value the grid stores in a cell. */
function isCellValue<T>(value: T): value is T & JSpreadsheetCellValue {
  return value === null || isString(value) || isNumber(value) || isBoolean(value);
}

function safeCoord<T>(value: T): number {
  const num = Number(value);
  return Number.isFinite(num) ? num : 0;
}

/** An instance's own root element: its `el`, its `element`, or a test stub's `root`. */
function ownRootElement(
  first: JSpreadsheetSpreadsheetInstance | JSpreadsheetWorksheetInstance,
): HTMLElement | null {
  if ('el' in first && first.el) return first.el;
  if ('element' in first && first.element) return first.element;
  if ('root' in first && first.root instanceof HTMLElement) return first.root;
  return null;
}

/**
 * Resolve the engine root `<div>` from a jspreadsheet instance. The vendor
 * wrapper does not hand us the element it created, so we derive it from the
 * instance: jspreadsheet-ce returns `WorksheetInstance[]`, and each worksheet's
 * `parent` is the `SpreadsheetInstance` whose `el`/`element` is the root div.
 * Single-instance and `root`-bearing shapes (e.g. the test stub) are covered as
 * fallbacks. Used to stamp the `data-jspreadsheet-host` marker and to target
 * teardown at the correct element.
 */
export function resolveEngineRootElement(
  instance: JSpreadsheetInstance | null,
): HTMLElement | null {
  if (!instance) return null;
  const first = Array.isArray(instance) ? instance[0] : instance;
  if (!isObject(first)) return null;
  const parent = 'parent' in first ? first.parent : null;
  if (parent && (parent.el || parent.element)) return parent.el ?? parent.element ?? null;
  return ownRootElement(first);
}

/** Report vendor callback failures while allowing typed dispatchers to run. */
function reportVendorCallbackError(callbackName: string, cause: unknown): void {
  // A throwing vendor callback cannot be rethrown into the grid's event loop.
  // oxlint-disable-next-line no-console -- the only place such an error can surface
  console.error(`[JSpreadsheetHost] vendor ${callbackName} callback threw`, cause);
}

/** A caller's configuration entry that the vendor would call. */
function isVendorCallback(value: unknown): value is JSpreadsheetVendorCallback {
  return typeof value === 'function';
}

/** The vendor's arguments, cut or padded to the callback's own parameter count. */
const fixedArguments = (args: readonly unknown[], arity: number) =>
  Array.from({ length: arity }, (_value, index) => args[index]);

/**
 * The caller's own handler for a vendor callback, called with the vendor's arguments as a
 * callback of `arity` parameters; a throw is reported, so the host's dispatcher still runs.
 */
function callerCallback(config: JSpreadsheetConfig, name: string, arity: number) {
  const handler = config[name];
  return (args: readonly unknown[]): void => {
    if (!isVendorCallback(handler)) return;
    try {
      handler(...fixedArguments(args, arity));
    } catch (error) {
      reportVendorCallbackError(name, error);
    }
  };
}

/** A context menu request dispatches first; the caller's handler then decides the items. */
function contextMenuCallback(options: JspreadsheetBridgeOptions) {
  const handler = options.config.contextMenu;
  // oxlint-disable-next-line quality/no-unknown-returns -- hands the vendor its items or the caller's answer unread
  return (...args: unknown[]): unknown => {
    const [, colIndex, rowIndex, event, items, , x, y] = fixedArguments(args, 8);
    const target = isObject(event) && 'target' in event ? event.target : null;
    options.dispatchContextMenuRequest(
      { x: safeCoord(colIndex ?? x), y: safeCoord(rowIndex ?? y) },
      rectFromElement(target),
    );
    if (!handler) return items;
    try {
      return handler(...fixedArguments(args, 8));
    } catch (error) {
      reportVendorCallbackError('contextMenu', error);
      return items;
    }
  };
}

/** Worksheet creation passes every vendor argument through to the caller's handler. */
function createWorksheetCallback(config: JSpreadsheetConfig) {
  const handler = config.oncreateworksheet;
  // oxlint-disable-next-line quality/no-unknown-returns -- hands the vendor the caller's answer unread
  return (...args: unknown[]): unknown => {
    try {
      if (handler) return handler(...args);
    } catch (error) {
      reportVendorCallbackError('oncreateworksheet', error);
    }
    return undefined;
  };
}

/**
 * Build the merged jspreadsheet config: the caller's `config` plus the engine
 * callback shims that translate into the typed dispatcher functions. Existing
 * callback handlers in `config` are preserved and run BEFORE the host
 * dispatchers so caller-supplied behavior wins. This bridged config is handed
 * to the vendor `<Spreadsheet>` wrapper as props — it is the host's single
 * engine-config builder.
 */
export function createBridgedConfig(options: JspreadsheetBridgeOptions): JSpreadsheetConfig {
  const { config } = options;
  // Vendor arguments: (worksheet, cell, x, y, ...) for cell callbacks; (instance, x1, y1, x2, y2).
  const change = callerCallback(config, 'onchange', 6),
    selection = callerCallback(config, 'onselection', 5),
    editionStart = callerCallback(config, 'oneditionstart', 4),
    editionEnd = callerCallback(config, 'oneditionend', 5),
    comments = callerCallback(config, 'oncomments', 4);
  return {
    ...config,
    onchange: (...args: unknown[]) => change(args),
    onselection: (...args: unknown[]) => {
      selection(args);
      const [, x1, y1, x2, y2] = args;
      options.dispatchSelectionChange({
        x1: safeCoord(x1),
        y1: safeCoord(y1),
        x2: safeCoord(x2),
        y2: safeCoord(y2),
      });
    },
    oneditionstart: (...args: unknown[]) => {
      editionStart(args);
      options.dispatchEditStart(safeCoord(args[3]), safeCoord(args[2]));
    },
    oneditionend: (...args: unknown[]) => {
      editionEnd(args);
      const [, , x, y, value] = args;
      options.dispatchEditEnd(safeCoord(y), safeCoord(x), isCellValue(value) ? value : null);
    },
    contextMenu: contextMenuCallback(options),
    oncomments: (...args: unknown[]) => {
      comments(args);
      const [, cell, x, y] = args;
      options.dispatchCellCommentRequest(
        { x: safeCoord(x), y: safeCoord(y) },
        rectFromElement(cell),
      );
    },
    oncreateworksheet: createWorksheetCallback(config),
  };
}

/** A host element the grid still runs in: the vendor marks it with its spreadsheet. */
function isInstanceElement<T extends HTMLElement>(
  element: T,
): element is T & JSpreadsheetCore.JspreadsheetInstanceElement {
  return 'spreadsheet' in element && Boolean(element.spreadsheet);
}

/** An instance that tears itself down, as older vendor builds return. */
function hasOwnDestroy<T>(value: T): value is T & { destroy(): void } {
  return isObject(value) && 'destroy' in value && typeof value.destroy === 'function';
}

/**
 * Destroy a jspreadsheet instance and clear the host children. The vendor
 * `<Spreadsheet>` wrapper performs no teardown, so this host calls
 * the vendor destroy function, keeping its shared input handlers until the last grid closes.
 */
export function teardownJspreadsheetInstance(
  host: HTMLElement,
  instance: JSpreadsheetInstance | null,
): void {
  try {
    if (isInstanceElement(host)) {
      jspreadsheet.destroy(host, jspreadsheet.spreadsheet.length === 1);
    } else if (hasOwnDestroy(instance)) {
      instance.destroy();
    }
  } catch {
    // jspreadsheet-ce destroy behavior differs across builds; fall through to
    // the manual child-clear below.
  }
  try {
    host.replaceChildren();
  } catch {
    while (host.firstChild) {
      host.removeChild(host.firstChild);
    }
  }
}
