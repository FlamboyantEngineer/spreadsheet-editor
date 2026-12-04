import { selectionAddress, writeCells } from '../model/editing.js';
import { createWorkbookEntityId } from '../model/extent.js';
import type {
  WorkbookChangeContext,
  WorkbookCommandResult,
  WorkbookOperation,
} from '../model/operations.js';
import { PendingSuggestionConflict } from '../model/pending-suggestions.js';
import { lockedChange } from '../model/presence.js';
import { attributeCellChanges } from '../model/provenance.js';
import { proposeWorkbookChange, type ReviewStamp } from '../model/review.js';
import { formatSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import type { StructureChange } from '../model/structure.js';
import { assertWorkbook, copyWorkbook, type Workbook } from '../model/workbook.js';
import { changedDraft, draftAt } from './cell-draft.js';
import { commandOperations } from './command-operations.js';
import { type CellTargets, immutableBaseline, mergeTargets } from './edit-targets.js';
import type { DraftText, EditorCore, PublishOptions } from './editor-core.js';
import { proposalConflict, showSuggestionConflict } from './editor-suggestion-conflict.js';
import { type HistoryPermission, recordChange } from './history.js';

/** A structure command's line change, which a review proposal records. */
type StructureOperation = { sheetId: string; change: StructureChange };

/** Operations a command already knows, and the cells it wrote, so it needs no workbook diff. */
export interface CommitOptions extends Pick<PublishOptions, 'deletedSuggestion'> {
  historyPermission?: HistoryPermission;
  postedCellProposal?: string | undefined;
  operations?: WorkbookOperation[] | undefined;
  targets?: CellTargets | undefined;
}
export interface MutateOptions extends CommitOptions {
  operation?: StructureOperation | undefined;
}
export interface DraftMutateOptions {
  operation?: StructureOperation | undefined;
  written?: CellTargets | undefined;
  draft?: DraftText;
}

export function stampOf({ actor }: EditorCore): ReviewStamp {
  return { id: createWorkbookEntityId('transaction'), time: new Date().toISOString(), actor };
}

function readOnlyMessage({ viewedVersion, live }: EditorCore) {
  const { props } = live.current;
  if (viewedVersion) return 'A saved version is read-only.';
  if (props.session === undefined) return null;
  if (props.value && !props.acceptChange)
    return 'A controlled workbook with a session requires acceptChange.';
  return props.session?.workbook() ? null : 'The workbook is still opening.';
}

/** Hands `next` to the host, then to the session or the editor's own state. */
export function publishChange(
  core: EditorCore,
  next: Workbook,
  {
    operations = commandOperations(core.workbook, next),
    source = 'user',
    deletedSuggestion,
  }: PublishOptions = {},
) {
  const { props } = core.live.current;
  const previous = core.workbook;
  assertWorkbook(next);
  let baseline: Workbook | undefined;
  const context: WorkbookChangeContext = {
    transactionId: (props.idFactory ?? createWorkbookEntityId)('transaction'),
    source,
    // The detached, frozen copy is made only for a host that reads it (SE-PERF-2.1).
    get baseline() {
      return (baseline ??= immutableBaseline(previous));
    },
    operations: structuredClone(operations),
  };
  if (deletedSuggestion !== undefined) context.deletedSuggestion = deletedSuggestion;
  const refused = readOnlyMessage(core);
  if (refused) {
    core.setNotice(refused);
    throw new Error(refused);
  }
  let accepted = next;
  try {
    if (props.acceptChange) {
      accepted = props.acceptChange(next, context);
      if (accepted !== next) assertWorkbook(accepted);
    } else {
      props.onChange?.(next, context);
    }
    if (props.session) props.session.change(accepted, context);
    else if (!props.value) core.setLocal(accepted);
  } catch (error) {
    core.setNotice(error instanceof Error ? error.message : 'The workbook change was rejected.');
    throw error;
  }
  core.latestWorkbook.current = accepted;
  return accepted;
}

/** Publishes `next` as one undo step. */
export function commitChange(
  core: EditorCore,
  next: Workbook,
  options: CommitOptions & { label: string },
) {
  const { label, operations, targets, historyPermission, postedCellProposal } = options;
  const { workbook, currentHistory } = core;
  if (next === workbook) return;
  const acceptedOperations = operations ?? commandOperations(workbook, next, targets);
  const { deletedSuggestion } = options;
  const accepted = publishChange(core, next, { operations: acceptedOperations, deletedSuggestion });
  core.setHistory(
    recordChange(
      currentHistory,
      { previous: workbook, next, accepted },
      {
        label,
        actorId: core.actor.id,
        operations: acceptedOperations,
        postedCellProposal,
        deletedSuggestion,
        permission:
          historyPermission ??
          (acceptedOperations.every((op) => op.kind === 'annotations') ? 'comment' : 'edit'),
      },
    ),
  );
  core.setEditingCell(false);
}

/** Why a change cannot be made now, already shown to the reader, or null when it can. */
export function refusedChange(core: EditorCore, next: Workbook) {
  const { workbook } = core;
  const { peers } = core.live.current;
  if (core.latestWorkbook.current !== workbook) {
    core.setNotice('The workbook changed before this action completed. Try again.');
    return true;
  }
  const locked = lockedChange(workbook, next, peers);
  if (locked) {
    core.warn(`${locked.name} is editing a cell in this selection. Try again after they finish.`);
    return true;
  }
  return false;
}

/** Commits a change, or proposes it in Reviewing mode, attributing the cells it writes. */
export function mutateChange(
  core: EditorCore,
  next: Workbook,
  { label, operation, operations, targets }: MutateOptions & { label: string },
) {
  const { canWrite, canEdit, actorId } = core.live.current;
  if (core.actor.id !== actorId) {
    core.warn('The acting user changed. Try the action again.');
    return false;
  }
  if (!core.canWrite || !canWrite || core.canEdit !== canEdit) {
    core.warn('This workbook is read-only.');
    return false;
  }
  if (!core.alive.current || refusedChange(core, next)) return false;
  const conflict = proposalConflict(core, targets);
  if (conflict) {
    showSuggestionConflict(core, conflict);
    return false;
  }
  try {
    return publishMutation(core, next, { label, operation, operations, targets });
  } catch (error) {
    if (!(error instanceof PendingSuggestionConflict)) throw error;
    showSuggestionConflict(core, error);
    return false;
  }
}

function publishMutation(
  core: EditorCore,
  next: Workbook,
  { label, operation, operations, targets }: MutateOptions & { label: string },
) {
  const { workbook, canSuggest, actor } = core;
  const accepted = canSuggest
    ? proposeWorkbookChange(workbook, { proposed: next, summary: label, operation }, stampOf(core))
    : operation
      ? next
      : attributeCellChanges(workbook, next, {
          actor,
          source: 'human',
          at: new Date().toISOString(),
          targets,
        });
  const posted = canSuggest && accepted !== workbook ? accepted.suggestions?.at(-1) : undefined;
  commitChange(core, accepted, {
    label: canSuggest ? `Suggest: ${label}` : label,
    historyPermission: canSuggest ? 'suggest' : 'edit',
    postedCellProposal:
      posted && !posted.structure && posted.changes.length ? posted.id : undefined,
    operations: canSuggest ? undefined : operations,
    targets,
  });
  if (canSuggest) {
    core.setSuggestionDiscussion(null);
    core.setPanel('suggestions');
    core.setPanelOpen(true);
  }
  return true;
}

/** The workbook with the selected cell's pending draft written, or null when it is locked. */
function withPendingDraft(
  core: EditorCore,
  pending: DraftText,
  operation: StructureOperation | undefined,
) {
  const { workbook, props, peers, actor } = core;
  const draftTargets: CellTargets = new Map();
  if (!changedDraft(core.display.previewWorkbook, pending)) return { base: workbook, draftTargets };
  draftTargets.set(pending.sheetId, [formatSpreadsheetAddress(pending.x, pending.y)]);
  let base = writeCells(workbook, [[pending.text]], {
    sheetId: pending.sheetId,
    x: pending.x,
    y: pending.y,
    idFactory: props.idFactory,
  });
  const locked = lockedChange(workbook, base, peers);
  if (locked) {
    core.warn(`${locked.name} is editing a cell in this selection. Try again after they finish.`);
    return null;
  }
  // Structural transforms move this attribution together with the authored cell; other
  // commands are attributed once, in `mutateChange`.
  if (core.canEdit && operation)
    base = attributeCellChanges(workbook, base, {
      actor,
      source: 'human',
      at: new Date().toISOString(),
      targets: draftTargets,
    });
  return { base, draftTargets };
}

/** Compose a draft and a command into one history entry. A null command result keeps the draft open. */
export function mutateWithDraftChange(
  core: EditorCore,
  transform: (base: Workbook) => Workbook | WorkbookCommandResult | null,
  { label, operation, written, draft }: DraftMutateOptions & { label: string },
): boolean {
  const pending = draft ?? draftAt(core.draftRef.current, core.sheet.id, core.selection);
  const prepared = withPendingDraft(core, pending, operation);
  if (!prepared) return false;
  const { base, draftTargets } = prepared;
  const conflict =
    core.canSuggest &&
    proposalConflict(core, written ? mergeTargets(written, draftTargets) : draftTargets);
  if (conflict) {
    showSuggestionConflict(core, conflict);
    return false;
  }
  const transformed = transform(base);
  if (!transformed) return false;
  const result =
    'workbook' in transformed ? transformed : { workbook: transformed, operations: undefined };
  const changed = mutateChange(core, result.workbook, {
    label,
    operation,
    operations: result.operations
      ? [...commandOperations(core.workbook, base, draftTargets), ...result.operations]
      : undefined,
    targets: written && mergeTargets(written, draftTargets),
  });
  if (!changed) return false;
  if (pending && core.draftRef.current === pending) core.setDraft(null);
  return true;
}

export type ReplaceReason = 'import' | 'new-workbook' | 'reset';

export function replaceWorkbookChange(
  core: EditorCore,
  next: Workbook,
  { label, reason }: { label: string; reason: ReplaceReason },
): boolean {
  const features = core.props.features;
  if (
    (reason === 'import' && features?.import === false) ||
    (reason === 'new-workbook' && features?.newWorkbook === false)
  )
    return false;
  if (
    !core.canEdit ||
    !mutateChange(core, next, {
      label,
      operations: [
        { kind: 'replace', reason, before: copyWorkbook(core.workbook), after: copyWorkbook(next) },
      ],
    })
  )
    return false;
  core.setDraft(null);
  return true;
}

/** A chrome command. Its result is ignored, except that a returned promise is awaited for failure. */
export type ChromeAction = () => void;

/** Runs a chrome command, showing a thrown or rejected failure as a notice. */
export function attemptAction(core: EditorCore, action: ChromeAction) {
  try {
    void Promise.resolve(action()).catch((cause: unknown) =>
      core.setNotice(cause instanceof Error ? cause.message : 'The action failed.'),
    );
  } catch (error) {
    core.setNotice(error instanceof Error ? error.message : 'The action failed.');
  }
}

/** Commits the selected cell's dirty formula-bar draft. */
export function applyFormula(core: EditorCore): boolean {
  const draft = core.draftRef.current;
  if (!changedDraft(core.display.previewWorkbook, draft)) return true;
  const address = draftAt(draft, core.sheet.id, core.selection)
    ? selectionAddress(core.selection)
    : formatSpreadsheetAddress(draft.x, draft.y);
  return mutateWithDraftChange(core, (base) => base, {
    label: `Edit ${address}`,
    draft,
    written: new Map(),
  });
}
