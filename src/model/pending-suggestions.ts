import { isString } from './decoding.js';
import { mapReferences } from './formula-references.js';
import { equal, WorkbookOperationConflict } from './operation-delta.js';
import type { WorkbookChangeContext, WorkbookOperation } from './operations.js';
import {
  creationUndoPatch,
  prepareProposalDeletion,
  prepareProposalUndo,
} from './proposal-undo.js';
import type { SpreadsheetSuggestion, SuggestedCellChange } from './review.js';
import type { Workbook } from './workbook.js';

type Targets = ReadonlyMap<string, ReadonlySet<string>>;
type Suggestions = Pick<Workbook, 'suggestions'>;
interface Overlap {
  suggestion: SpreadsheetSuggestion;
  cell: SuggestedCellChange;
}

const active = (item: SpreadsheetSuggestion) =>
  item.status === 'pending' && !item.outdated && !item.structure;
const canonicalAddress = (address: string) => address.trim().replaceAll('$', '').toUpperCase();

/** The active discussion covering one of the targeted worksheet cells. */
export function findPendingSuggestion(
  workbook: Suggestions,
  targets: Targets,
): Overlap | undefined {
  for (const suggestion of workbook.suggestions ?? []) {
    if (!active(suggestion)) continue;
    const cell = suggestion.changes.find((change) =>
      targets.get(change.sheetId)?.has(canonicalAddress(change.address)),
    );
    if (cell) return { suggestion, cell };
  }
}

export class PendingSuggestionConflict extends WorkbookOperationConflict {
  readonly suggestionId: string;
  constructor(readonly overlap: Overlap) {
    const { suggestion, cell } = overlap;
    super(`suggestions/${suggestion.id}/${cell.sheetId}/${cell.address}`);
    this.name = 'PendingSuggestionConflict';
    this.suggestionId = suggestion.id;
    this.message = `A pending suggestion already covers ${cell.sheetId}!${cell.address}. Reply in its discussion.`;
  }
}

export function checkPendingTargets(
  workbook: Suggestions,
  changes: readonly SuggestedCellChange[],
) {
  if (!changes.length || !workbook.suggestions?.length) return;
  const targets = new Map<string, Set<string>>();
  for (const cell of changes) {
    let addresses = targets.get(cell.sheetId);
    if (!addresses) {
      addresses = new Set();
      targets.set(cell.sheetId, addresses);
    }
    addresses.add(canonicalAddress(cell.address));
  }
  const overlap = findPendingSuggestion(workbook, targets);
  if (overlap) throw new PendingSuggestionConflict(overlap);
}

/** Two reviewers can independently create proposals before either sees the other's transaction. */
export function checkConcurrentSuggestions(
  current: Suggestions,
  operation: Extract<WorkbookOperation, { kind: 'annotations' }>,
) {
  if (!current.suggestions?.length || !operation.after.suggestions?.length) return;
  const prior = new Set(operation.before.suggestions?.filter(active).map((item) => item.id));
  const incoming = operation.after.suggestions.filter(
    (item) => active(item) && !prior.has(item.id),
  );
  if (!incoming.length) return;
  const accounted = new Set([...prior, ...incoming.map((item) => item.id)]);
  const concurrent = current.suggestions.filter((item) => !accounted.has(item.id));
  if (concurrent.length)
    checkPendingTargets(
      { suggestions: concurrent },
      incoming.flatMap((item) => item.changes),
    );
}

const omit = (value: SuggestedCellChange['before']) =>
  isString(value) ? mapReferences(value, () => '#REF!') : value;

/** Only the coordinates and qualifiers of recorded references can change during a structural edit. */
function withoutReferences(cell: SuggestedCellChange) {
  return { ...cell, address: undefined, before: omit(cell.before), after: omit(cell.after) };
}

function amended(
  old: SpreadsheetSuggestion,
  item: SpreadsheetSuggestion,
  movesReferences: boolean,
) {
  return (
    old.summary !== item.summary ||
    old.createdAt !== item.createdAt ||
    old.updatedAt !== item.updatedAt ||
    !equal(old.author, item.author) ||
    (!equal(old.changes, item.changes) &&
      (!movesReferences ||
        !equal(old.changes.map(withoutReferences), item.changes.map(withoutReferences))))
  );
}

function checkRetainedSuggestion(
  old: SpreadsheetSuggestion,
  item: SpreadsheetSuggestion,
  movesReferences: boolean,
) {
  const released = item.status === 'pending' && !active(item) && !movesReferences;
  if (old.changes[0] && (released || amended(old, item, movesReferences)))
    throw new PendingSuggestionConflict({ suggestion: old, cell: old.changes[0] });
}

/** A new submission cannot replace a published proposal or occupy a cell already under review. */
function checkSubmittedAnnotations(
  operation: Extract<WorkbookOperation, { kind: 'annotations' }>,
  movesReferences: boolean,
  undoId?: string,
) {
  const previous = new Map(
    operation.before.suggestions
      ?.filter((item) => !item.structure && item.changes.length)
      .map((item) => [item.id, item]),
  );
  const registered: SpreadsheetSuggestion[] = [],
    added: SpreadsheetSuggestion[] = [];
  for (const item of operation.after.suggestions ?? []) {
    const old = previous.get(item.id);
    previous.delete(item.id);
    const occupied = old && active(old);
    if (occupied) checkRetainedSuggestion(old, item, movesReferences);
    if (active(item)) (occupied ? registered : added).push(item);
  }
  for (const old of previous.values())
    if (old.changes[0] && old.id !== undoId)
      throw new PendingSuggestionConflict({ suggestion: old, cell: old.changes[0] });
  for (const item of added) {
    checkPendingTargets({ suggestions: registered }, item.changes);
    registered.push(item);
  }
}

export function submittedSuggestionOperations(
  current: Workbook,
  { source, operations, deletedSuggestion }: WorkbookChangeContext,
): WorkbookOperation[] {
  const movesReferences = operations.some((op) =>
    ['lines', 'sheet-rename', 'sheet-delete', 'sheet-add'].includes(op.kind),
  );
  const posting = source === 'undo' ? creationUndoPatch(operations) : undefined;
  return operations.map((op) => {
    if (op.kind !== 'annotations') return op;
    // Undo of a creation follows the withdrawal rule; a deletion must name its suggestion.
    const undo =
      op === posting
        ? prepareProposalUndo(current, op)
        : deletedSuggestion
          ? prepareProposalDeletion(current, op, deletedSuggestion)
          : undefined;
    checkSubmittedAnnotations(op, movesReferences, undo?.id);
    return undo?.operation ?? op;
  });
}
