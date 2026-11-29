import { describe, expect, it } from 'vitest';
import { applyWorkbookTransaction } from './apply-operations.js';
import { annotationOperation, type WorkbookChangeContext } from './operations.js';
import { requireDefined } from './require-defined.js';
import {
  addWorkbookComment,
  decideSuggestion,
  deleteSuggestion,
  proposeWorkbookChange,
  replyToSuggestion,
} from './review.js';
import { createWorkbook, type Workbook } from './workbook.js';

const stamp = (id: string, actor = 'reviewer') => ({
  id,
  actor: { id: actor, name: actor },
  time: '2026-01-01T00:00:00Z',
});
const raw = createWorkbook([['old']]);
const posted = () =>
  proposeWorkbookChange(
    raw,
    { proposed: createWorkbook([['new']]), summary: 'Change' },
    stamp('s'),
  );
const apply = (
  current: Workbook,
  baseline: Workbook,
  next: Workbook,
  source: WorkbookChangeContext['source'] = 'user',
) =>
  applyWorkbookTransaction(current, {
    baseline,
    operations: [annotationOperation(baseline, next)],
    source,
    deletedSuggestion: 's',
    transactionId: 'delete',
  });

describe('SE-REVIEW-7.2: deleting a suggestion', () => {
  it('removes the reviewer’s own pending suggestion with its discussion and replies', () => {
    const replied = replyToSuggestion(posted(), { id: 's', text: 'Why?' }, stamp('r', 'peer'));
    const kept = addWorkbookComment(replied, 'Separate', stamp('w', 'peer'));
    const deleted = deleteSuggestion(kept, 's', 'reviewer');
    expect(deleted.suggestions).toBeUndefined();
    expect(deleted.comments?.map((thread) => thread.id)).toEqual(['w']);
    expect(deleted.worksheets).toEqual(raw.worksheets);
    // The cell is free for a new suggestion.
    expect(() =>
      proposeWorkbookChange(
        deleted,
        { proposed: createWorkbook([['other']]), summary: 'Other' },
        stamp('t', 'peer'),
      ),
    ).not.toThrow();
  });

  it('refuses another person’s suggestion and a decided one', () => {
    expect(() => deleteSuggestion(posted(), 's', 'peer')).toThrow('Only the reviewer');
    const decided = decideSuggestion(posted(), { id: 's', decision: 'rejected' }, stamp('d', 'a'));
    expect(() => deleteSuggestion(decided, 's', 'reviewer')).toThrow('no longer pending');
    expect(() => deleteSuggestion(posted(), 'missing', 'reviewer')).toThrow('no longer pending');
  });

  it('applies a deletion from an older snapshot over replies added since, even after a peer replied', () => {
    const first = posted();
    const deleted = deleteSuggestion(first, 's', 'reviewer');
    const replied = replyToSuggestion(first, { id: 's', text: 'Why?' }, stamp('r', 'peer'));
    const other = addWorkbookComment(replied, 'Separate', stamp('w', 'peer'));
    const result = apply(other, first, deleted);
    expect(result.suggestions).toBeUndefined();
    expect(result.comments?.map((thread) => thread.id)).toEqual(['w']);
    // Without naming the suggestion, a removal is a stale replacement and stays refused.
    expect(() =>
      applyWorkbookTransaction(other, {
        baseline: first,
        operations: [annotationOperation(first, deleted)],
        source: 'user',
        transactionId: 'stale',
      }),
    ).toThrow('Reply in its discussion');
    // Redo of the deletion takes the same path.
    expect(apply(replied, first, deleted, 'redo').suggestions).toBeUndefined();
  });

  it('rejects a deletion once the suggestion was decided', () => {
    const first = posted();
    const deleted = deleteSuggestion(first, 's', 'reviewer');
    const decided = decideSuggestion(first, { id: 's', decision: 'accepted' }, stamp('d', 'a'));
    expect(() => apply(decided, first, deleted)).toThrow();
    expect(requireDefined(decided.suggestions)[0].status).toBe('accepted');
  });
});
