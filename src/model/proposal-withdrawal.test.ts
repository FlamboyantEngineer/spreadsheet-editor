import { describe, expect, it } from 'vitest';
import {
  applyWorkbookOperations,
  applyWorkbookTransaction,
  initializeWorkbookIdentities,
} from './apply-operations.js';
import {
  annotationOperation,
  collectLineGrowthOperations,
  invertWorkbookOperations,
  type WorkbookChangeContext,
  writeCellsWithOperations,
} from './operations.js';
import { proposalWithdrawalLocked } from './proposal-withdrawal.js';
import { requireDefined } from './require-defined.js';
import {
  addWorkbookComment,
  decideSuggestion,
  deleteCommentEntry,
  proposeWorkbookChange,
  replyToComment,
  replyToSuggestion,
} from './review.js';
import { assertWorkbook, createWorkbook, type Workbook } from './workbook.js';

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
const suggestion = (book: Workbook) => requireDefined(book.suggestions)[0];
const thread = (book: Workbook) => requireDefined(book.comments)[0];
const decide = (book: Workbook, status: 'accepted' | 'rejected') =>
  decideSuggestion(book, { id: 's', decision: status }, stamp('decision', 'author'));
const live = (
  current: Workbook,
  baseline: Workbook,
  operations: WorkbookChangeContext['operations'],
  source: WorkbookChangeContext['source'] = 'undo',
) => applyWorkbookTransaction(current, { baseline, operations, source, transactionId: 'live' });
const inverse = (first: Workbook) => invertWorkbookOperations([annotationOperation(raw, first)]);
const withdraw = (current: Workbook, first: Workbook) => live(current, first, inverse(first));

describe('SE-REVIEW-7.1: undo of a posted cell proposal', () => {
  it('withdraws the original after author-only replies and rebases over an independent thread', () => {
    const first = posted();
    const own = replyToSuggestion(first, { id: 's', text: 'One further detail' }, stamp('own'));
    const other = addWorkbookComment(own, 'Separate discussion', stamp('workbook', 'peer'));
    expect(proposalWithdrawalLocked(other, suggestion(other))).toBe(false);
    const undone = withdraw(other, first);
    expect(undone.suggestions).toBeUndefined();
    expect(undone.comments?.map((t) => t.id)).toEqual(['workbook']);
    expect(withdraw(first, first)).toEqual(raw);
    expect(() =>
      live(first, first, [
        ...inverse(first),
        { kind: 'workbook-metadata', before: {}, after: { name: 'unrelated' } },
      ]),
    ).toThrow('Reply in its discussion');
    for (const source of ['user', 'host-command', 'redo'] as const)
      expect(() => live(first, first, inverse(first), source)).toThrow('Reply in its discussion');
    const incomplete = structuredClone(first);
    delete incomplete.suggestions;
    expect(() => live(first, first, [annotationOperation(first, incomplete)])).toThrow(
      'Reply in its discussion',
    );
    const mixed = addWorkbookComment(raw, 'Unrelated change', stamp('extra'));
    expect(() => live(first, first, [annotationOperation(first, mixed)])).toThrow(
      'Reply in its discussion',
    );
  });
  it('can undo posting into a new identified row and column', () => {
    let index = 0;
    const idFactory = (kind: string) => kind + ++index;
    const baseline = initializeWorkbookIdentities(raw, idFactory);
    const proposed = writeCellsWithOperations(baseline, [['value']], {
      sheetId: 'sheet-1',
      x: 1,
      y: 1,
      idFactory,
    }).workbook;
    const first = proposeWorkbookChange(
      baseline,
      { proposed, summary: 'New location' },
      stamp('s'),
    );
    const creation = [
      ...collectLineGrowthOperations(baseline.worksheets[0], first.worksheets[0]),
      annotationOperation(baseline, first),
    ];
    expect(creation.filter((op) => op.kind === 'lines')).toHaveLength(2);
    expect(live(first, first, invertWorkbookOperations(creation))).toEqual(baseline);
  });
  it.each(['forward', 'reverse'] as const)(
    'uses a legacy %s discussion link and checks for a concurrent peer reply',
    (link) => {
      const first = posted();
      if (link === 'reverse') delete suggestion(first).commentThreadId;
      else delete thread(first).suggestion;
      const own = replyToComment(first, { id: thread(first).id, text: 'Own note' }, stamp('own'));
      expect(withdraw(own, first)).toEqual(raw);
      const peer = replyToComment(
        first,
        { id: thread(first).id, text: 'Other reader' },
        stamp('peer', 'other'),
      );
      expect(suggestion(peer).withdrawalLocked).toBe(true);
      delete suggestion(peer).withdrawalLocked;
      expect(() => withdraw(peer, first)).toThrow('Reply in its discussion');
      const deleted = deleteCommentEntry(
        peer,
        { threadId: thread(peer).id, postId: 'peer' },
        'other',
      );
      expect(thread(deleted).entries).toHaveLength(1);
      // oxlint-disable-next-line unicorn/prefer-structured-clone -- a JSON round trip, as storage and transport do
      expect(() => withdraw(JSON.parse(JSON.stringify(deleted)), first)).toThrow(
        'Reply in its discussion',
      );
      const reverted = live(
        peer,
        peer,
        invertWorkbookOperations([annotationOperation(first, peer)]),
      );
      expect(thread(reverted).entries).toHaveLength(1);
      expect(suggestion(reverted).withdrawalLocked).toBe(true);
      expect(() => withdraw(reverted, first)).toThrow('Reply in its discussion');
    },
  );
  it.each(['accepted', 'rejected'] as const)(
    'retains a %s decision after live history reopens the original',
    (status) => {
      const first = posted();
      const decision = decide(first, status);
      expect(suggestion(decision).withdrawalLocked).toBe(true);
      expect(() => withdraw(decision, first)).toThrow('Reply in its discussion');
      expect(() => live(decision, decision, [annotationOperation(decision, raw)])).toThrow(
        'Reply in its discussion',
      );
      // Earlier writers persisted only decision metadata. Live replay must carry that evidence forward.
      delete suggestion(decision).withdrawalLocked;
      const undo = invertWorkbookOperations([annotationOperation(first, decision)]);
      const restored = live(decision, decision, undo);
      expect(suggestion(restored)).toMatchObject({ status: 'pending', withdrawalLocked: true });
      // oxlint-disable-next-line unicorn/prefer-structured-clone -- a JSON round trip, as storage and transport do
      expect(() => withdraw(JSON.parse(JSON.stringify(restored)), first)).toThrow(
        'Reply in its discussion',
      );
      expect(applyWorkbookOperations(decision, undo).suggestions).toEqual(first.suggestions);
    },
  );
  it('accepts a pending legacy proposal without a discussion and validates the optional persisted marker', () => {
    const legacy = posted();
    delete legacy.comments;
    delete suggestion(legacy).commentThreadId;
    expect(withdraw(legacy, legacy)).toEqual(raw);
    const restoredThread = replyToSuggestion(
      legacy,
      { id: 's', text: 'My first reply' },
      stamp('own'),
    );
    expect(withdraw(restoredThread, legacy)).toEqual(raw);
    Object.assign(suggestion(legacy), { withdrawalLocked: 'invalid' });
    expect(() => assertWorkbook(legacy)).toThrow('suggestion');
  });
});
