import type { SpreadsheetComment, SpreadsheetSuggestion } from './review.js';
import type { Workbook } from './workbook.js';

type Review = Pick<Workbook, 'suggestions' | 'comments'>;

/** Earlier workbooks may link the discussion from just one side. */
export function belongsToSuggestion(thread: SpreadsheetComment, item: SpreadsheetSuggestion) {
  return thread.suggestion ? thread.suggestion === item.id : thread.id === item.commentThreadId;
}

const cellProposal = (item: SpreadsheetSuggestion) => !item.structure && item.changes.length > 0;
const acted = (item: SpreadsheetSuggestion) =>
  Boolean(item.withdrawalLocked || item.decidedAt || item.decidedBy || item.status !== 'pending');
const participated = (thread: SpreadsheetComment, item: SpreadsheetSuggestion) =>
  thread.decision?.suggestion === item.id ||
  thread.entries.some((post) => post.author !== item.author.id);

export function proposalWithdrawalLocked(workbook: Review, item: SpreadsheetSuggestion): boolean {
  return (
    acted(item) ||
    Boolean(
      workbook.comments?.some(
        (thread) => belongsToSuggestion(thread, item) && participated(thread, item),
      ),
    )
  );
}

/** Index discussion owners once when carrying evidence across a live history transition. */
function rememberLocks(workbook: Review, locked: Set<string>) {
  const byId = new Map<string, SpreadsheetSuggestion>();
  const threads = new Map(workbook.comments?.map((thread) => [thread.id, thread]));
  for (const item of workbook.suggestions ?? []) {
    if (!cellProposal(item)) continue;
    byId.set(item.id, item);
    const thread = item.commentThreadId && threads.get(item.commentThreadId);
    if (acted(item) || (thread && belongsToSuggestion(thread, item) && participated(thread, item)))
      locked.add(item.id);
  }
  for (const thread of threads.values()) {
    const owner = thread.suggestion && byId.get(thread.suggestion);
    if (owner && !locked.has(owner.id) && participated(thread, owner)) locked.add(owner.id);
  }
}

/** Preserve observed participation and decisions across live undo, deleted posts and JSON reloads. */
export function retainProposalWithdrawalLocks(previous: Review, next: Workbook): Workbook {
  if (!next.suggestions?.some((item) => cellProposal(item) && !item.withdrawalLocked)) return next;
  const locked = new Set<string>();
  rememberLocks(previous, locked);
  rememberLocks(next, locked);
  if (!next.suggestions.some((item) => !item.withdrawalLocked && locked.has(item.id))) return next;
  return {
    ...next,
    suggestions: next.suggestions.map((item) =>
      !item.withdrawalLocked && locked.has(item.id) ? { ...item, withdrawalLocked: true } : item,
    ),
  };
}
