import { formatWorksheetCell } from '../calculation/cell-format.js';
import { calculationCellKey } from '../calculation/publication.js';
import {
  createSpreadsheetCopy,
  pasteSpreadsheetCopy,
  type SpreadsheetCopy,
} from '../model/clipboard.js';
import { pasteSize } from '../model/clipboard-size.js';
import { parseDelimited, serializeDelimited } from '../model/delimited.js';
import { selectionCells, writeCells } from '../model/editing.js';
import { equal } from '../model/operation-delta.js';
import { authoredCellState } from '../model/operations.js';
import { formatSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import type { CellInput, Workbook } from '../model/workbook.js';
import { type CellDraft, draftAt } from './cell-draft.js';
import {
  clipboardHtml,
  readBrowserClipboard,
  readClipboardEvent,
  type SpreadsheetClipboardData,
  writeBrowserClipboard,
  writeClipboardEvent,
} from './clipboard-payload.js';
import { blockTargets, mergeTargets } from './edit-targets.js';
import type { EditorCore, NativeDraft } from './editor-core.js';
import { mutateWithDraftChange } from './editor-transactions.js';

/** The selection as the reader sees it: shown values, and the draft in its cell. */
function displayedSelection(core: EditorCore, cells: CellInput[][], draft: NativeDraft) {
  const { sheet, selection, props, display } = core;
  const output = display.shown.result?.worksheets.find((item) => item.id === sheet.id)?.values;
  return cells.map((row, dy) =>
    row.map((cell, dx) => {
      const x = selection.x1 + dx,
        y = selection.y1 + dy;
      const key = calculationCellKey(sheet.id, x, y);
      if (draft && x === selection.x1 && y === selection.y1) return draft.text;
      if (!display.readyCells.has(key)) return cell;
      const hint = display.presentation?.cells[key];
      const format = display.previewSheet.formats?.[formatSpreadsheetAddress(x, y)];
      if (hint?.text !== undefined) return hint.text;
      return formatWorksheetCell(
        output?.[y]?.[x] ?? null,
        format ?? (hint?.defaultUnit ? { kind: 'unit', unit: hint.defaultUnit } : undefined),
        props.display,
      );
    }),
  );
}

function prepareCopy(core: EditorCore, cut: boolean) {
  const { sheet, selection, props, display } = core;
  const pending = core.draftRef.current;
  const native = core.nativeDraftRef.current;
  const selected = draftAt(pending, sheet.id, selection);
  const nativeCell = native?.x === selection.x1 && native.y === selection.y1 ? native : null;
  const visible = selected && selected.text !== String(display.authored) ? selected : nativeCell;
  const draft = visible && visible.text !== String(display.authored) ? visible : null;
  const source = draft
    ? writeCells(display.previewWorkbook, [[draft.text]], {
        sheetId: sheet.id,
        x: draft.x,
        y: draft.y,
        idFactory: props.idFactory,
      })
    : display.previewWorkbook;
  const origin = globalThis.crypto.getRandomValues(new Uint32Array(4)).join('-');
  const copy = createSpreadsheetCopy(
    source,
    { sheetId: sheet.id, range: selection },
    { text: '', cut },
  );
  const values = displayedSelection(core, copy.cells, draft);
  const text = serializeDelimited(values);
  return {
    pending,
    native,
    values,
    data: { text, origin },
    cached: { copy: { ...copy, text }, origin },
  };
}

function browserCopy({ data, values }: ReturnType<typeof prepareCopy>) {
  return { text: data.text, html: clipboardHtml(data.origin, values) };
}

function mayFinishWrite(core: EditorCore) {
  const current = core.live.current;
  return (
    core.alive.current &&
    current.canWrite &&
    current.canEdit === core.canEdit &&
    current.actorId === core.actor.id
  );
}

function rememberCopy(
  core: EditorCore,
  { pending, native, cached }: ReturnType<typeof prepareCopy>,
  keptOrigin: boolean,
) {
  if (!core.alive.current) return;
  if (
    cached.copy.cut &&
    (core.draftRef.current !== pending || core.nativeDraftRef.current !== native)
  ) {
    cached.copy.cut = false;
    core.warn('The cell edit changed while copying. Nothing was cut. Try Cut again.');
  } else if (cached.copy.cut && !keptOrigin) {
    core.warn('The clipboard only retained plain text. The cells were copied.');
  } else if (cached.copy.cut && !mayFinishWrite(core)) {
    cached.copy.cut = false;
    core.warn('Editing permissions changed while copying. The cells were copied.');
  }
  core.copied.current = keptOrigin ? cached : null;
}

/** Copies through a host adapter or the asynchronous browser clipboard used by menus. */
export async function copyCells(core: EditorCore, cut = false) {
  if (cut && !core.canWrite) return;
  const prepared = prepareCopy(core, cut);
  const adapter = core.props.clipboard;
  let keptOrigin = false;
  if (adapter?.rich) {
    await adapter.rich.write(prepared.data);
    keptOrigin = true;
  } else if (adapter) await adapter.writeText(prepared.data.text);
  else keptOrigin = await writeBrowserClipboard(browserCopy(prepared));
  rememberCopy(core, prepared, keptOrigin);
}

/** The browser's trusted copy and cut events do not need asynchronous clipboard permission. */
export function copyToClipboardEvent(core: EditorCore, transfer: DataTransfer, cut: boolean) {
  if (cut && !core.canWrite) return;
  const prepared = prepareCopy(core, cut);
  writeClipboardEvent(transfer, browserCopy(prepared));
  rememberCopy(core, prepared, true);
}

/** A pending read may finish after typing starts elsewhere in a pasted block or its cut source. */
function protectPaste(
  core: EditorCore,
  drafts: CellDraft[],
  transform: (base: Workbook) => Workbook,
) {
  return (base: Workbook) => {
    const next = transform(base);
    for (const draft of drafts) {
      const previous = base.worksheets.find((sheet) => sheet.id === draft.sheetId);
      const target = next.worksheets.find((sheet) => sheet.id === draft.sheetId);
      if (!previous || !target || previous === target) continue;
      const address = formatSpreadsheetAddress(draft.x, draft.y);
      if (!equal(authoredCellState(previous, address), authoredCellState(target, address))) {
        core.warn('The destination edit changed while pasting. Try Paste again.');
        return null;
      }
    }
    return next;
  };
}

/** Writes an external clipboard block through the normal draft and transaction path. */
export function pasteValues(
  core: EditorCore,
  values: CellInput[][],
  { x, y, drafts = [] }: { x: number; y: number; drafts?: CellDraft[] },
) {
  const { sheet, props } = core;
  if (!core.canWrite) return;
  mutateWithDraftChange(
    core,
    protectPaste(core, drafts, (base) =>
      writeCells(base, values, { sheetId: sheet.id, x, y, idFactory: props.idFactory }),
    ),
    { label: 'Paste cells', written: blockTargets(sheet.id, { x, y }, values) },
  );
}

/** A reviewed rich paste touches every tiled destination and, for a cut, its source. */
function reviewPasteTargets(core: EditorCore, copy: SpreadsheetCopy) {
  if (!core.canSuggest || !core.workbook.suggestions?.length) return;
  const { x1, y1 } = core.selection;
  const { width, height } = pasteSize(copy, core.selection);
  const range = { x1, y1, x2: x1 + width - 1, y2: y1 + height - 1 };
  const targets = new Map([[core.sheet.id, selectionCells(range).map((cell) => cell.address)]]);
  return copy.cut
    ? mergeTargets(
        targets,
        new Map([[copy.sheetId, selectionCells(copy.selection).map((cell) => cell.address)]]),
      )
    : targets;
}

function pasteData(core: EditorCore, data: SpreadsheetClipboardData, drafts: CellDraft[] = []) {
  if (!mayFinishWrite(core)) return;
  const { sheet, selection, props, copied } = core;
  const at = { x: selection.x1, y: selection.y1 };
  const cached = copied.current;
  if (
    !cached ||
    cached.origin !== data.origin ||
    cached.copy.text.replaceAll('\r\n', '\n') !== data.text.replaceAll('\r\n', '\n')
  ) {
    pasteValues(core, parseDelimited(data.text), { ...at, drafts });
    return;
  }
  const changed = mutateWithDraftChange(
    core,
    protectPaste(core, drafts, (base) =>
      pasteSpreadsheetCopy(base, cached.copy, {
        sheetId: sheet.id,
        ...at,
        destination: selection,
        idFactory: props.idFactory,
      }),
    ),
    { label: 'Paste cells', written: reviewPasteTargets(core, cached.copy) },
  );
  if (changed && cached.copy.cut) copied.current = null;
}

export function pasteFromClipboardEvent(core: EditorCore, transfer: DataTransfer) {
  if (!core.canWrite) return;
  const data = readClipboardEvent(transfer);
  if (data) pasteData(core, data);
}

export async function pasteFromClipboard(core: EditorCore) {
  if (!core.canWrite) return;
  const draft = core.draftRef.current;
  const native = core.nativeDraftRef.current;
  const adapter = core.props.clipboard;
  const data = adapter?.rich
    ? await adapter.rich.read()
    : adapter
      ? { text: await adapter.readText() }
      : await readBrowserClipboard();
  if (!data || !mayFinishWrite(core)) return;
  const nextNative = core.nativeDraftRef.current;
  const nextFormula = core.draftRef.current;
  const drafts: CellDraft[] = [];
  if (nextNative && nextNative !== native)
    drafts.push({ ...nextNative, sheetId: core.live.current.sheetId });
  if (nextFormula && nextFormula !== draft) drafts.push(nextFormula);
  if (drafts.some((newer) => draftAt(newer, core.sheet.id, core.selection))) {
    core.warn('The destination edit changed while pasting. Try Paste again.');
    return;
  }
  pasteData(core, data, drafts);
}
