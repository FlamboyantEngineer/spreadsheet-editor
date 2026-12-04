import { formatSelectedCells, type StyleChange } from '../model/cell-styles.js';
import {
  borderCells,
  clearSelection,
  mergeSelection,
  selectionAddress,
  selectionCells,
  writeCells,
} from '../model/editing.js';
import { extendWorksheetIdentities } from '../model/extent.js';
import { changeWorkbookStructureWithOperations } from '../model/operations.js';
import { proposalWithdrawalLocked } from '../model/proposal-withdrawal.js';
import { requireDefined } from '../model/require-defined.js';
import type { CellFormat } from '../model/review.js';
import { parseSpreadsheetRange } from '../model/spreadsheet-addressing.js';
import type { StructureChange } from '../model/structure.js';
import type { CellInput, Worksheet } from '../model/workbook.js';
import { attemptAction } from './chrome-action.js';
import { blockTargets } from './edit-targets.js';
import type { EditorCore } from './editor-core.js';
import { proposalConflict, showSuggestionConflict } from './editor-suggestion-conflict.js';
import {
  mutateChange,
  mutateWithDraftChange,
  publishChange,
  refusedChange,
} from './editor-transactions.js';
import { redoStep, undoPosting, undoStep } from './history.js';

/** The grid reports the kind of change and the authored cells it knows it touched. */
export type WorksheetEdit = { kind: 'layout' } | { kind: 'cells'; addresses?: readonly string[] };

function withLayout(
  previous: Worksheet,
  next: Worksheet,
  idFactory: EditorCore['props']['idFactory'],
) {
  const updated = {
    ...previous,
    ...(previous.rowIds && { rowIds: previous.rowIds.slice() }),
    ...(previous.columnIds && { columnIds: previous.columnIds.slice() }),
  };
  for (const field of ['columns', 'rows', 'minDimensions', 'freezeColumns'] as const) {
    if (next[field] === undefined) delete updated[field];
    else Object.assign(updated, { [field]: next[field] });
  }
  extendWorksheetIdentities(updated, idFactory);
  return updated;
}

/** Applies a worksheet the grid changed: a layout change keeps the draft, a cell edit ends it. */
export function updateSheet(core: EditorCore, next: Worksheet, change?: WorksheetEdit) {
  const { workbook } = core;
  const previous = workbook.worksheets.find((value) => value.id === next.id);
  if (!previous) return false;
  const edit = change ?? (next.data === previous.data ? { kind: 'layout' } : { kind: 'cells' });
  if (edit.kind === 'layout')
    return mutateWithDraftChange(
      core,
      (base) => ({
        ...base,
        worksheets: base.worksheets.map((value) =>
          value.id === next.id ? withLayout(value, next, core.props.idFactory) : value,
        ),
      }),
      { label: 'Update worksheet layout' },
    );
  // Native cell commits already contain the native editor's protected draft.
  const changed = mutateChange(
    core,
    {
      ...workbook,
      worksheets: workbook.worksheets.map((sheet) => (sheet.id === next.id ? next : sheet)),
    },
    { label: 'Edit cells', targets: edit.addresses && new Map([[next.id, edit.addresses]]) },
  );
  if (changed) core.setDraft(null);
  return changed;
}

export function proposeCells(
  core: EditorCore,
  values: CellInput[][],
  { x, y, native = false }: { x: number; y: number; native?: boolean },
) {
  const { workbook, sheet, props } = core;
  const targets = blockTargets(sheet.id, { x, y }, values);
  const conflict = native && proposalConflict(core, targets);
  if (conflict) {
    showSuggestionConflict(core, conflict);
    // The grid's synchronous preflight must throw to retain the active native editor.
    throw conflict;
  }
  const changed = mutateChange(
    core,
    writeCells(workbook, values, { sheetId: sheet.id, x, y, idFactory: props.idFactory }),
    { label: 'Edit cells', targets },
  );
  if (changed) core.setDraft(null);
  return changed;
}

export function formatSelection(
  core: EditorCore,
  properties: StyleChange,
  format?: CellFormat | null,
) {
  const { props, sheet, selection } = core;
  if (format && props.formatting?.kinds && !props.formatting.kinds.includes(format.kind))
    throw new Error('The host does not support this number format.');
  if (format?.decimals !== undefined && props.formatting?.decimalPlaces === false)
    throw new Error('The host does not support decimal-place overrides.');
  const cells = selectionCells(selection);
  mutateWithDraftChange(
    core,
    (base) =>
      formatSelectedCells(
        base,
        { sheetId: sheet.id, cells, idFactory: props.idFactory },
        { properties, format },
      ),
    {
      label: `Format ${selectionAddress(selection)}`,
      written: new Map([[sheet.id, cells.map((cell) => cell.address)]]),
    },
  );
}

export type BorderKind = 'all' | 'outside' | 'none' | 'top' | 'right' | 'bottom' | 'left';

export function borderSelection(core: EditorCore, kind: BorderKind) {
  const { sheet, selection, props } = core;
  mutateWithDraftChange(
    core,
    (base) =>
      borderCells(base, { sheetId: sheet.id, range: selection, idFactory: props.idFactory }, kind),
    { label: `Set ${kind} borders`, written: selectedReviewTargets(core) },
  );
}

function selectedReviewTargets(core: EditorCore) {
  return core.canSuggest
    ? new Map([[core.sheet.id, selectionCells(core.selection).map((cell) => cell.address)]])
    : undefined;
}

export function clearCells(core: EditorCore, formatting = false) {
  const { sheet, selection } = core;
  return mutateWithDraftChange(
    core,
    (base) => clearSelection(base, { sheetId: sheet.id, range: selection }, formatting),
    {
      label: formatting ? 'Clear formatting' : 'Clear cells',
      written: selectedReviewTargets(core),
    },
  );
}

export function mergeCells(core: EditorCore, unmerge = false) {
  if (!core.canEdit) return;
  const { sheet, selection, props } = core;
  mutateWithDraftChange(
    core,
    (base) =>
      mergeSelection(
        base,
        { sheetId: sheet.id, range: selection, idFactory: props.idFactory },
        unmerge,
      ),
    { label: unmerge ? 'Unmerge cells' : 'Merge cells' },
  );
}

/** A host may still offer the last locally posted proposal after another client has replied. */
function blocksProposalWithdrawal(core: EditorCore, direction: 'undo' | 'redo') {
  if (direction !== 'undo') return false;
  const history = core.props.undo ? core.acceptedHistory.current : core.currentHistory;
  const posting = undoPosting(history, core.workbook);
  return (
    !!posting &&
    (posting.author.id !== core.actor.id ||
      posting.status !== 'pending' ||
      !core.capabilities.suggest ||
      core.props.features?.suggestions === false ||
      proposalWithdrawalLocked(core.workbook, posting))
  );
}

/** Whether the host or the reader's current capabilities permit the next history command. */
export function canTakeHistoryStep(core: EditorCore, direction: 'undo' | 'redo'): boolean {
  if (blocksProposalWithdrawal(core, direction)) return false;
  const host = core.props.undo;
  if (host) return core.canWrite && (direction === 'undo' ? host.canUndo : host.canRedo);
  const entry =
    direction === 'undo' ? core.currentHistory.past.at(-1) : core.currentHistory.future[0];
  if (!entry || entry.actorId !== core.actor.id || core.mode === 'read') return false;
  switch (entry.permission) {
    case 'edit':
      return core.canEdit;
    case 'decide':
      return core.canDecide;
    case 'comment':
      return core.canComment;
    case 'suggest':
      return core.capabilities.suggest && core.props.features?.suggestions !== false;
  }
}

/** One step back or forward, through the host's undo manager when it has one. */
export function historyStep(core: EditorCore, direction: 'undo' | 'redo') {
  if (
    !canTakeHistoryStep(core, direction) ||
    !core.alive.current ||
    core.latestWorkbook.current !== core.workbook ||
    (!core.props.value && core.props.session && core.props.session.workbook() !== core.workbook) ||
    core.live.current.props !== core.props ||
    core.live.current.actorId !== core.actor.id ||
    core.live.current.canEdit !== core.canEdit ||
    core.live.current.canWrite !== core.canWrite
  )
    return;
  const host = core.props.undo;
  if (host) {
    attemptAction(core, () => (direction === 'undo' ? host.undo() : host.redo()));
    return;
  }
  const step =
    direction === 'undo'
      ? undoStep(core.currentHistory, core.workbook)
      : redoStep(core.currentHistory, core.workbook);
  if (!step || refusedChange(core, step.target)) return;
  publishChange(core, step.target, {
    operations: step.operations,
    source: direction,
    deletedSuggestion: step.deletedSuggestion,
  });
  core.setDraft(null);
  core.setHistory(step.history);
}

/** Whether a line change splits a merged range of the active worksheet. */
function crossesMerge(
  sheet: Worksheet,
  { axis, kind, index }: StructureChange,
  [first, last]: [number, number],
) {
  return Object.entries(sheet.mergeCells ?? {}).some(([address, [columns, rows]]) => {
    const range = requireDefined(parseSpreadsheetRange(address));
    const start = axis === 'row' ? range.start.y : range.start.x;
    const end = start + (axis === 'row' ? rows : columns) - 1;
    return kind === 'insert' ? index > start && index <= end : first <= end && last >= start;
  });
}

/** Inserts or deletes the selected lines, asking first when the change splits a merge. */
export function structureChange(
  core: EditorCore,
  { axis, kind }: Pick<StructureChange, 'axis' | 'kind'>,
  after = false,
) {
  if (!core.canEdit) {
    core.warn('Worksheet structure can be changed only in Authoring mode.');
    return;
  }
  const { sheet, selection, props } = core;
  const first = axis === 'row' ? selection.y1 : selection.x1,
    last = axis === 'row' ? selection.y2 : selection.x2;
  const change = { axis, kind, index: after ? last + 1 : first, count: last - first + 1 };
  const apply = () =>
    mutateWithDraftChange(
      core,
      (base) =>
        changeWorkbookStructureWithOperations(
          base,
          { sheetId: sheet.id, idFactory: props.idFactory },
          change,
        ),
      {
        label: `${kind === 'insert' ? 'Insert' : 'Delete'} ${axis}${last > first ? 's' : ''}`,
        operation: { sheetId: sheet.id, change },
      },
    );
  if (crossesMerge(sheet, change, [first, last])) {
    core.pendingStructure.current = apply;
    core.setDialog('confirm-structure');
  } else apply();
}
