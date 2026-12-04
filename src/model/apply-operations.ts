import { isString } from './decoding.js';
import { createWorkbookEntityId, type WorkbookIdFactory, worksheetExtent } from './extent.js';
import { checkDeletedLines } from './line-conflicts.js';
import { applyWorkbookOperations } from './operation-apply.js';
import { equal, WorkbookOperationConflict } from './operation-delta.js';
import type { WorkbookChangeContext, WorkbookOperation } from './operations.js';
import { submittedSuggestionOperations } from './pending-suggestions.js';
import { retainProposalWithdrawalLocks } from './proposal-withdrawal.js';
import { requireDefined } from './require-defined.js';
import { checkSheetDeletions } from './sheet-delete-conflicts.js';
import { assertWorkbook, copyWorkbook, type Workbook } from './workbook.js';

export { applyWorkbookOperations } from './operation-apply.js';
export { WorkbookOperationConflict } from './operation-delta.js';

type Transaction = WorkbookChangeContext;
const formulaInput = (value: unknown): value is string =>
  isString(value) && value.trimStart().startsWith('=');

/** An operation whose cells or suggestions hold sheet references. */
const referential = (operation: WorkbookOperation) =>
  (operation.kind === 'cells' &&
    operation.changes.some((change) => formulaInput(change.after.value))) ||
  (operation.kind === 'annotations' &&
    !equal(operation.before.suggestions, operation.after.suggestions));

/** Formulas and suggestions name sheets, so they need the baseline's sheet names. */
function checkReferences(current: Workbook, transaction: Transaction) {
  const changedReferences = transaction.baseline.worksheets.some(
    (sheet) =>
      current.worksheets.find((candidate) => candidate.id === sheet.id)?.name !== sheet.name,
  );
  if (changedReferences && transaction.operations.some(referential))
    throw new WorkbookOperationConflict('referential-input-baseline');
}

/** Anchored comments and suggestions cannot follow lines that moved since the baseline. */
function checkStructuralAnnotations(
  operation: Extract<WorkbookOperation, { kind: 'annotations' }>,
) {
  const previous = new Map(operation.before.comments?.map((comment) => [comment.id, comment]));
  for (const comment of operation.after.comments ?? []) {
    const before = previous.get(comment.id);
    const moved = !before || before.range !== comment.range || before.sheetId !== comment.sheetId;
    if (comment.range && moved) throw new WorkbookOperationConflict('structural-comment-baseline');
  }
  if (!equal(operation.before.suggestions, operation.after.suggestions))
    throw new WorkbookOperationConflict('structural-suggestion-baseline');
}

/** Positional operations are rejected after a concurrent structure change. */
function checkStructuralOperation(operation: WorkbookOperation) {
  if (['geometry', 'merges', 'replace', 'line-frame'].includes(operation.kind))
    throw new WorkbookOperationConflict('structural-baseline');
  if (
    operation.kind === 'cells' &&
    operation.changes.some(
      (change) => !change.rowId || !change.columnId || formulaInput(change.after.value),
    )
  )
    throw new WorkbookOperationConflict('structural-cell-baseline');
  if (operation.kind === 'annotations') checkStructuralAnnotations(operation);
}

function checkStructure(current: Workbook, transaction: Transaction) {
  const changedStructure = transaction.baseline.worksheets.some((sheet) => {
    const target = current.worksheets.find((candidate) => candidate.id === sheet.id);
    return (
      !target || !equal(sheet.rowIds, target.rowIds) || !equal(sheet.columnIds, target.columnIds)
    );
  });
  if (changedStructure) transaction.operations.forEach(checkStructuralOperation);
}

/**
 * Transaction baseline supplies structural causality. Positional layout/anchor changes
 * are rejected after concurrent structure changes, rather than applied to another entity.
 */
export function applyWorkbookTransaction(
  current: Workbook,
  transaction: WorkbookChangeContext,
  options: { appliedTransactionIds?: ReadonlySet<string> } = {},
): Workbook {
  if (!transaction.transactionId || options.appliedTransactionIds?.has(transaction.transactionId))
    throw new WorkbookOperationConflict('transaction-id');
  assertWorkbook(transaction.baseline);
  if (
    transaction.operations.some((operation) => operation.kind === 'sheet-rename') &&
    !equal(current, transaction.baseline)
  )
    throw new WorkbookOperationConflict('referential-rename-baseline');
  checkDeletedLines(current, transaction);
  checkSheetDeletions(current, transaction);
  checkReferences(current, transaction);
  checkStructure(current, transaction);
  const operations = submittedSuggestionOperations(current, transaction);
  const next = applyWorkbookOperations(current, operations);
  return operations.some((op) => op.kind === 'annotations' || op.kind === 'replace')
    ? retainProposalWithdrawalLocks(current, next)
    : next;
}

/** Persist this initialized snapshot once before opening concurrent editing sessions. */
export function initializeWorkbookIdentities(
  workbook: Workbook,
  idFactory: WorkbookIdFactory = createWorkbookEntityId,
): Workbook {
  const next = copyWorkbook(workbook);
  for (const sheet of next.worksheets) {
    const extent = worksheetExtent(sheet, next);
    sheet.rowIds ??= [];
    sheet.columnIds ??= [];
    while (sheet.rowIds.length < extent.rows) sheet.rowIds.push(idFactory('row'));
    while (sheet.columnIds.length < extent.columns) sheet.columnIds.push(idFactory('column'));
  }
  assertWorkbook(next);
  return next;
}

/** Bounded session deduplication; host durable identity lookup can cover older/restarted work. */
export function createWorkbookOperationBinding(
  host: {
    getSnapshot(): Workbook;
    hasTransaction?(id: string): boolean;
    /** Authorize and persist synchronously in one serialized lane; throw only before mutation. */
    commit(workbook: Workbook, transaction: WorkbookChangeContext): void;
  },
  options: { rememberTransactions?: number } = {},
) {
  const capacity = options.rememberTransactions ?? 10_000;
  if (!Number.isSafeInteger(capacity) || capacity < 1)
    throw new RangeError('Transaction memory capacity must be a positive integer.');
  const accepted = new Set<string>();
  const applying = new Set<string>();
  return {
    applyTransaction(_next: Workbook, transaction: WorkbookChangeContext): Workbook {
      const id = transaction.transactionId;
      if (applying.has(id)) throw new WorkbookOperationConflict('transaction-id');
      applying.add(id);
      try {
        if (host.hasTransaction?.(id)) throw new WorkbookOperationConflict('transaction-id');
        const next = applyWorkbookTransaction(host.getSnapshot(), transaction, {
          appliedTransactionIds: accepted,
        });
        host.commit(next, transaction);
        accepted.add(id);
        if (accepted.size > capacity)
          accepted.delete(requireDefined(accepted.values().next().value));
        return next;
      } finally {
        applying.delete(id);
      }
    },
  };
}
