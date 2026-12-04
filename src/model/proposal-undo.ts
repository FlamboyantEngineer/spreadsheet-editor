import { equal } from './operation-delta.js';
import type { WorkbookOperation } from './operations.js';
import { belongsToSuggestion, proposalWithdrawalLocked } from './proposal-withdrawal.js';
import type { SpreadsheetSuggestion } from './review.js';
import type { Workbook } from './workbook.js';

type Annotation = Extract<WorkbookOperation, { kind: 'annotations' }>;
const authoredProposal = (item: SpreadsheetSuggestion) => ({
  ...item,
  commentThreadId: undefined,
  withdrawalLocked: undefined,
});

/** A creation inverse removes just the new pending cell proposal and its discussion. */
function removedProposal(op: Annotation) {
  const before = op.before.suggestions ?? [],
    after = op.after.suggestions ?? [];
  if (before.length !== after.length + 1) return;
  const ids = new Set(after.map((item) => item.id));
  const original = before.find((item) => !ids.has(item.id));
  if (!original || !original.changes.length || original.structure || original.status !== 'pending')
    return;
  if (
    !equal(
      before.filter((item) => item !== original),
      after,
    )
  )
    return;
  const otherThreads =
    op.before.comments?.filter((thread) => !belongsToSuggestion(thread, original)) ?? [];
  if (equal(otherThreads, op.after.comments ?? [])) return original;
}

/** Suggestion records without the lock the editor may add. */
const records = (side: Annotation['before']) =>
  side.suggestions?.map((item) => ({ ...item, withdrawalLocked: undefined }));

/** Proposal creation can extend identities. The editor can also record monotonic participation evidence. */
function companion(operation: WorkbookOperation) {
  if (operation.kind === 'lines') return operation.extentOnly && operation.action === 'delete';
  if (
    operation.kind !== 'annotations' ||
    !equal(operation.before.comments, operation.after.comments)
  )
    return false;
  return equal(records(operation.before), records(operation.after));
}

export function creationUndoPatch(operations: readonly WorkbookOperation[]) {
  const posting = operations.find(
    (op): op is Annotation =>
      op.kind === 'annotations' &&
      (op.before.suggestions?.length ?? 0) === (op.after.suggestions?.length ?? 0) + 1,
  );
  return posting && operations.every((op) => op === posting || companion(op)) ? posting : undefined;
}

/** Rebase a removal over the proposal's current discussion, so concurrent replies go with it. */
function rebasedRemoval(current: Workbook, op: Annotation, original: SpreadsheetSuggestion) {
  const latest = current.suggestions?.find((item) => item.id === original.id);
  if (!latest || latest.status !== 'pending') return;
  if (!equal(authoredProposal(original), authoredProposal(latest))) return;
  const recorded = op.before.comments?.filter((thread) => !belongsToSuggestion(thread, original));
  const discussion =
    current.comments?.filter((thread) => belongsToSuggestion(thread, latest)) ?? [];
  return {
    id: original.id,
    operation: {
      ...op,
      before: {
        ...op.before,
        comments: recorded || discussion.length ? [...(recorded ?? []), ...discussion] : undefined,
        suggestions: op.before.suggestions?.map((item) => (item === original ? latest : item)),
      },
    },
  };
}

/** Rebase the creation inverse only over the posting reviewer's own subsequent discussion activity. */
export function prepareProposalUndo(current: Workbook, op: Annotation) {
  const original = removedProposal(op);
  if (!original || proposalWithdrawalLocked(op.before, original)) return;
  const latest = current.suggestions?.find((item) => item.id === original.id);
  if (!latest || proposalWithdrawalLocked(current, latest)) return;
  return rebasedRemoval(current, op, original);
}

/** An explicit deletion of a pending proposal also removes its discussion, replies included. */
export function prepareProposalDeletion(current: Workbook, op: Annotation, id: string) {
  const original = removedProposal(op);
  return original?.id === id ? rebasedRemoval(current, op, original) : undefined;
}
