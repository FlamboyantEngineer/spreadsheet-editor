import { equal, WorkbookOperationConflict } from './operation-delta.js';
import type { WorkbookChangeContext, WorkbookOperation } from './operations.js';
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
    (!movesReferences && !equal(old.changes, item.changes))
  );
}

/** A new submission cannot replace a published proposal or occupy a cell already under review. */
function checkSubmittedAnnotations(
  operation: Extract<WorkbookOperation, { kind: 'annotations' }>,
  movesReferences: boolean,
) {
  const previous = new Map(
    operation.before.suggestions?.filter(active).map((item) => [item.id, item]),
  );
  const registered: SpreadsheetSuggestion[] = [],
    added: SpreadsheetSuggestion[] = [];
  for (const item of operation.after.suggestions ?? []) {
    if (!active(item)) continue;
    const old = previous.get(item.id);
    if (!old) added.push(item);
    else {
      if (old.changes[0] && amended(old, item, movesReferences))
        throw new PendingSuggestionConflict({ suggestion: old, cell: old.changes[0] });
      registered.push(item);
    }
  }
  for (const item of added) {
    checkPendingTargets({ suggestions: registered }, item.changes);
    registered.push(item);
  }
}

export function checkSubmittedSuggestions({ source, operations }: WorkbookChangeContext) {
  if (source === 'undo' || source === 'redo') return;
  const movesReferences = operations.some(
    (op) => op.kind === 'lines' || op.kind === 'sheet-rename' || op.kind === 'sheet-delete',
  );
  for (const op of operations)
    if (op.kind === 'annotations') checkSubmittedAnnotations(op, movesReferences);
}
