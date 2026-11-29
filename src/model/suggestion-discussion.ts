import { belongsToSuggestion, retainProposalWithdrawalLocks } from './proposal-withdrawal.js';
import { requireDefined } from './require-defined.js';
import type {
  ReviewStamp,
  SpreadsheetComment,
  SpreadsheetSuggestion,
  SuggestedCellChange,
} from './review.js';
import { replyToComment } from './review-comments.js';
import { formatSpreadsheetAddress, parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import { assertWorkbook, copyWorkbook, type Workbook } from './workbook.js';

/** A cell discussion covers its changes on the first sheet; structure concerns the workbook. */
function suggestionAnchor(changes: SuggestedCellChange[]) {
  const anchor = changes[0];
  if (!anchor) return { scope: 'workbook' as const };
  let { x: x1, y: y1 } = requireDefined(parseSpreadsheetAddress(anchor.address));
  let x2 = x1,
    y2 = y1;
  for (const change of changes) {
    if (change.sheetId !== anchor.sheetId) continue;
    const { x, y } = requireDefined(parseSpreadsheetAddress(change.address));
    x1 = Math.min(x1, x);
    y1 = Math.min(y1, y);
    x2 = Math.max(x2, x);
    y2 = Math.max(y2, y);
  }
  const range =
    formatSpreadsheetAddress(x1, y1) +
    (x1 === x2 && y1 === y2 ? '' : ':' + formatSpreadsheetAddress(x2, y2));
  return { sheetId: anchor.sheetId, range };
}

export function openSuggestionThread(
  next: Workbook,
  changes: SuggestedCellChange[],
  { summary, stamp }: { summary: string; stamp: ReviewStamp },
) {
  (next.comments ??= []).push({
    id: stamp.id + '-thread',
    ...suggestionAnchor(changes),
    state: 'open',
    suggestion: stamp.id,
    entries: [
      { id: stamp.id + '-post', author: stamp.actor.id, text: summary, createdAt: stamp.time },
    ],
  });
}

/** Find a suggestion discussion in either direction, including earlier version-1 workbooks. */
export function linkedThread(workbook: Workbook, { id, commentThreadId }: SpreadsheetSuggestion) {
  return (
    workbook.comments?.find(
      (thread) => thread.id === commentThreadId && (!thread.suggestion || thread.suggestion === id),
    ) ?? workbook.comments?.find((thread) => thread.suggestion === id)
  );
}

function restoreThread(
  next: Workbook,
  suggestion: SpreadsheetSuggestion,
  { text, stamp }: { text: string; stamp: ReviewStamp },
): SpreadsheetComment {
  const previousId = suggestion.commentThreadId;
  const id =
    previousId && !next.comments?.some((item) => item.id === previousId)
      ? previousId
      : stamp.id + '-thread';
  const thread: SpreadsheetComment = {
    id,
    ...suggestionAnchor(suggestion.structure ? [] : suggestion.changes),
    state: 'open',
    suggestion: suggestion.id,
    entries: [{ id: stamp.id, author: stamp.actor.id, text: text.trim(), createdAt: stamp.time }],
  };
  (next.comments ??= []).push(thread);
  return thread;
}

/** Add a reply to an open suggestion, creating its missing legacy discussion on the first reply. */
export function replyToSuggestion(
  workbook: Workbook,
  { id, text }: { id: string; text: string },
  stamp: ReviewStamp,
): Workbook {
  const suggestion = workbook.suggestions?.find((item) => item.id === id);
  if (!suggestion || suggestion.status !== 'pending' || suggestion.outdated)
    throw new Error('The suggestion is no longer open for discussion.');
  if (!text.trim()) throw new TypeError('A reply needs text.');
  const existing = linkedThread(workbook, suggestion);
  const next = existing
    ? replyToComment(workbook, { id: existing.id, text }, stamp)
    : copyWorkbook(workbook);
  if (existing && existing.suggestion === id && existing.id === suggestion.commentThreadId)
    return next;
  const thread = linkedThread(next, suggestion) ?? restoreThread(next, suggestion, { text, stamp });
  thread.suggestion = id;
  requireDefined(next.suggestions?.find((item) => item.id === id)).commentThreadId = thread.id;
  assertWorkbook(next);
  return retainProposalWithdrawalLocks(workbook, next);
}

/**
 * Delete a pending suggestion its own reviewer made, with its discussion and every reply in it.
 * The cells it reserved become available again. Hosts authorize the change as for any other edit.
 */
export function deleteSuggestion(workbook: Workbook, id: string, actorId: string): Workbook {
  const suggestion = workbook.suggestions?.find((item) => item.id === id);
  if (!suggestion || suggestion.status !== 'pending')
    throw new Error('The suggestion is no longer pending.');
  if (suggestion.author.id !== actorId)
    throw new Error('Only the reviewer who made this suggestion can delete it.');
  const next = copyWorkbook(workbook);
  next.suggestions = requireDefined(next.suggestions).filter((item) => item.id !== id);
  if (!next.suggestions.length) delete next.suggestions;
  next.comments = next.comments?.filter((thread) => !belongsToSuggestion(thread, suggestion));
  if (!next.comments?.length) delete next.comments;
  assertWorkbook(next);
  return next;
}
