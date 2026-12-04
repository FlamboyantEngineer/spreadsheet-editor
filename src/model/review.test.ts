import { describe, expect, it } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { formatCells, writeCells } from './editing.js';
import { requireDefined } from './require-defined.js';
import {
  addComment,
  addWorkbookComment,
  decideSuggestion,
  deleteCommentEntry,
  editCommentEntry,
  findOpenComment,
  previewSuggestions,
  proposeWorkbookChange,
  replyToComment,
  replyToSuggestion,
  type ReviewStamp,
  setCommentState,
  toggleCommentReaction,
} from './review.js';
import { changeWorkbookStructure } from './structure.js';
import { assertWorkbook, copyWorkbook, createWorkbook } from './workbook.js';

const alex = { id: 'alex', name: 'Alex' },
  morgan = { id: 'morgan', name: 'Morgan' };
const stamp = (id: string, actor = alex): ReviewStamp => ({
  id,
  actor,
  time: '2026-11-10T12:00:00.000Z',
});

describe('SE-REVIEW-1.1: persisted threaded comments', () => {
  it('round-trips anchors, authors, replies, resolution and reactions without changing cells', () => {
    const source = createWorkbook([['1E-25', '=1-A1']]);
    let next = addComment(
      source,
      { sheetId: 'sheet-1', range: 'B1', text: 'Check the precision' },
      stamp('thread'),
    );
    next = replyToComment(next, { id: 'thread', text: 'Confirmed' }, stamp('reply', morgan));
    next = toggleCommentReaction(
      next,
      { threadId: 'thread', postId: 'reply' },
      { emoji: '👍', actorId: alex.id },
    );
    next = setCommentState(next, { id: 'thread', state: 'resolved' }, stamp('resolve', morgan));
    // oxlint-disable-next-line unicorn/prefer-structured-clone -- a JSON round trip, as storage and transport do
    const stored = copyWorkbook(JSON.parse(JSON.stringify(next)));
    expect(stored.comments?.[0]).toMatchObject({
      range: 'B1',
      state: 'resolved',
      resolvedBy: 'morgan',
      resolvedAt: '2026-11-10T12:00:00.000Z',
      entries: [
        { author: 'alex', createdAt: '2026-11-10T12:00:00.000Z' },
        { author: 'morgan', reactions: { '👍': ['alex'] } },
      ],
    });
    expect(stored.worksheets).toEqual(source.worksheets);
    expect(source.comments).toBeUndefined();
    expect(() =>
      replyToComment(stored, { id: 'thread', text: 'New reply' }, stamp('later')),
    ).toThrow('Reopen');
    next = setCommentState(stored, { id: 'thread', state: 'open' }, stamp('reopen'));
    expect(next.comments?.[0].resolvedBy).toBeUndefined();
    expect(next.comments?.[0].resolvedAt).toBeUndefined();
    expect(
      replyToComment(next, { id: 'thread', text: 'Reopened' }, stamp('later')).comments?.[0]
        .entries,
    ).toHaveLength(3);
  });
  it('restricts edit/delete to the post author and preserves immutable source snapshots', () => {
    const workbook = addComment(
      createWorkbook(),
      { sheetId: 'sheet-1', range: 'A1', text: 'Original' },
      stamp('thread'),
    );
    expect(() =>
      editCommentEntry(
        workbook,
        { threadId: 'thread', postId: 'thread' },
        { text: 'Changed', actorId: morgan.id, time: stamp('a').time },
      ),
    ).toThrow('author');
    expect(() =>
      deleteCommentEntry(workbook, { threadId: 'thread', postId: 'thread' }, morgan.id),
    ).toThrow('author');
    const next = editCommentEntry(
      workbook,
      { threadId: 'thread', postId: 'thread' },
      { text: 'Changed', actorId: alex.id, time: stamp('a').time },
    );
    expect(next.comments?.[0].entries[0]).toMatchObject({
      text: 'Changed',
      editedAt: stamp('a').time,
    });
    expect(workbook.comments?.[0].entries[0].text).toBe('Original');
    expect(
      deleteCommentEntry(next, { threadId: 'thread', postId: 'thread' }, alex.id).comments,
    ).toEqual([]);
  });
  it('validates imported comment authors, dates, identities and reaction lists', () => {
    const original = addComment(
      createWorkbook(),
      { sheetId: 'sheet-1', range: 'A1', text: 'Text' },
      stamp('thread'),
    );
    const duplicate = structuredClone(original);
    requireDefined(duplicate.comments).push(structuredClone(requireDefined(duplicate.comments)[0]));
    expect(() => copyWorkbook(duplicate)).toThrow('comment ids');
    const malformed = structuredClone(original);
    requireDefined(malformed.comments)[0].entries[0].createdAt = 'invalid';
    expect(() => copyWorkbook(malformed)).toThrow('comment entry');
    const earlierThreadFormat = structuredClone(original) as unknown as {
      comments: Record<string, unknown>[];
    };
    const thread = earlierThreadFormat.comments[0];
    thread.posts = thread.entries;
    thread.resolved = false;
    delete thread.entries;
    delete thread.state;
    expect(() => copyWorkbook(earlierThreadFormat as never)).toThrow('comment thread');
  });
  it('SE-REVIEW-1.1: records who resolved a thread and clears it on reopening', () => {
    const open = addComment(
      createWorkbook(),
      { sheetId: 'sheet-1', range: 'A1', text: 'Text' },
      stamp('thread'),
    );
    const resolved = setCommentState(open, { id: 'thread', state: 'resolved' }, stamp('r', morgan));
    expect(resolved.comments?.[0]).toMatchObject({
      state: 'resolved',
      resolvedBy: 'morgan',
      resolvedAt: '2026-11-10T12:00:00.000Z',
    });
    expect(open.comments?.[0].state).toBe('open');
    const reopened = setCommentState(resolved, { id: 'thread', state: 'open' }, stamp('o'));
    expect(reopened.comments?.[0]).not.toHaveProperty('resolvedBy');
    expect(reopened.comments?.[0]).not.toHaveProperty('resolvedAt');
  });
});

describe('SE-REVIEW-2.1: tracked suggestions', () => {
  it('keeps canonical values unchanged until acceptance and retains the decision record', () => {
    const source = createWorkbook([['1E-25', '=1-A1']]);
    const proposed = writeCells(source, [['2E-25']], { sheetId: 'sheet-1', x: 0, y: 0 });
    const review = proposeWorkbookChange(
      source,
      { proposed, summary: 'Edit A1' },
      stamp('suggestion', morgan),
    );
    expect(review.worksheets).toEqual(source.worksheets);
    const accepted = decideSuggestion(
      review,
      { id: 'suggestion', decision: 'accepted' },
      stamp('decision'),
    );
    expect(accepted.worksheets[0].data[0][0]).toBe('2E-25');
    expect(calculateWorkbook(accepted).worksheets[0].values[0][1]).toMatchObject({
      numerator: '4999999999999999999999999',
      denominator: '5000000000000000000000000',
    });
    expect(accepted.suggestions?.[0]).toMatchObject({ status: 'accepted', decidedBy: alex });
    expect(review.suggestions?.[0].status).toBe('pending');
  });
  it('rejects without applying and refuses stale or already decided proposals', () => {
    const source = createWorkbook([['1']]);
    const review = proposeWorkbookChange(
      source,
      {
        proposed: writeCells(source, [['2']], { sheetId: 'sheet-1', x: 0, y: 0 }),
        summary: 'Edit',
      },
      stamp('suggestion'),
    );
    const rejected = decideSuggestion(
      review,
      { id: 'suggestion', decision: 'rejected' },
      stamp('decision'),
    );
    expect(rejected.worksheets[0].data).toEqual([['1']]);
    expect(() =>
      decideSuggestion(rejected, { id: 'suggestion', decision: 'accepted' }, stamp('again')),
    ).toThrow('pending');
    const conflicting = writeCells(review, [['3']], { sheetId: 'sheet-1', x: 0, y: 0 });
    expect(() =>
      decideSuggestion(conflicting, { id: 'suggestion', decision: 'accepted' }, stamp('decision')),
    ).toThrow('not been overwritten');
    expect(conflicting.worksheets[0].data).toEqual([['3']]);
  });
  it('tracks formatting, including blank cells, separately from canonical numeric values', () => {
    const source = createWorkbook([['1E-25']]);
    const next = formatCells(
      source,
      { sheetId: 'sheet-1', range: { x1: 0, y1: 0, x2: 1, y2: 0 } },
      { properties: { 'font-weight': 'bold' }, format: { kind: 'percent', decimals: 30 } },
    );
    const review = proposeWorkbookChange(
      source,
      { proposed: next, summary: 'Bold percent' },
      stamp('format'),
    );
    expect(review.worksheets[0].style).toBeUndefined();
    const accepted = decideSuggestion(
      review,
      { id: 'format', decision: 'accepted' },
      stamp('decision'),
    );
    expect(accepted.worksheets[0].style?.B1).toBe('font-weight: bold');
    expect(accepted.worksheets[0].formats?.A1).toEqual({ kind: 'percent', decimals: 30 });
    expect(accepted.worksheets[0].data[0][0]).toBe('1E-25');
  });
  it('applies structural proposals and moves comments added after the proposal', () => {
    const source = createWorkbook([['1'], ['=A1']]);
    const operation = {
      sheetId: 'sheet-1',
      change: { axis: 'row', kind: 'insert', index: 0, count: 1 },
    } as const;
    let review = proposeWorkbookChange(
      source,
      {
        proposed: changeWorkbookStructure(source, 'sheet-1', operation.change),
        summary: 'Insert row',
        operation,
      },
      stamp('structure'),
    );
    review = addComment(
      review,
      { sheetId: 'sheet-1', range: 'A2', text: 'Move this anchor too' },
      stamp('comment'),
    );
    const accepted = decideSuggestion(
      review,
      { id: 'structure', decision: 'accepted' },
      stamp('decision'),
    );
    expect(accepted.worksheets[0].data[2][0]).toBe('=A2');
    expect(accepted.comments?.find((thread) => thread.id === 'comment')?.range).toBe('A3');
    expect(
      accepted.comments?.find((thread) => thread.id === accepted.suggestions?.[0].commentThreadId),
    ).toMatchObject({
      scope: 'workbook',
      suggestion: 'structure',
      state: 'resolved',
      decision: { decision: 'accept', suggestion: 'structure' },
    });
    expect(accepted.suggestions?.[0].status).toBe('accepted');
  });
});

describe('SE-REVIEW-7.1: conversation and reviewer overlay contracts', () => {
  it('prevents overlapping open threads, keeps workbook scope, and reopens a resolved range', () => {
    let workbook = addComment(
      createWorkbook(),
      { sheetId: 'sheet-1', range: 'A1:B2', text: 'Range' },
      stamp('range'),
    );
    expect(findOpenComment(workbook, 'sheet-1', 'B2:C3')?.id).toBe('range');
    expect(() =>
      addComment(
        workbook,
        { sheetId: 'sheet-1', range: 'B2', text: 'Duplicate' },
        stamp('duplicate'),
      ),
    ).toThrow('already');
    workbook = setCommentState(workbook, { id: 'range', state: 'resolved' }, stamp('resolve'));
    workbook = addComment(
      workbook,
      { sheetId: 'sheet-1', range: 'B2', text: 'Another' },
      stamp('next'),
    );
    workbook = addWorkbookComment(workbook, 'Whole workbook', stamp('whole'));
    expect(requireDefined(workbook.comments).at(-1)).toMatchObject({ scope: 'workbook' });
    expect(requireDefined(requireDefined(workbook.comments).at(-1)).range).toBeUndefined();
  });
  it('keeps the first proposal and shares its discussion without touching canonical calculations', () => {
    const original = createWorkbook([['1', '=A1*2']]);
    let workbook = proposeWorkbookChange(
      original,
      {
        proposed: writeCells(original, [['2']], { sheetId: 'sheet-1', x: 0, y: 0 }),
        summary: 'Edit',
      },
      stamp('first', morgan),
    );
    for (const actor of [alex, morgan]) {
      expect(() =>
        proposeWorkbookChange(
          workbook,
          {
            proposed: writeCells(workbook, [['3']], { sheetId: 'sheet-1', x: 0, y: 0 }),
            summary: 'Edit again',
          },
          stamp('second', actor),
        ),
      ).toThrow('Reply in its discussion');
    }
    workbook = replyToSuggestion(
      workbook,
      { id: 'first', text: 'Please consider 3.' },
      stamp('reply', alex),
    );
    expect(workbook.comments?.[0].entries).toHaveLength(2);
    expect(workbook.suggestions).toHaveLength(1);
    expect(workbook.comments).toHaveLength(1);
    expect(requireDefined(workbook.suggestions)[0].changes[0]).toMatchObject({
      before: '1',
      after: '2',
    });
    expect(previewSuggestions(workbook, alex.id)).toBe(workbook);
    const preview = previewSuggestions(workbook, morgan.id);
    expect(calculateWorkbook(preview).worksheets[0].values[0][1]).toMatchObject({ numerator: '4' });
    expect(calculateWorkbook(workbook).worksheets[0].values[0][1]).toMatchObject({
      numerator: '2',
    });
    expect(findOpenComment(workbook, 'sheet-1', 'A1')).toBeUndefined();
    const accepted = decideSuggestion(
      workbook,
      { id: 'first', decision: 'accepted' },
      stamp('decision'),
    );
    expect(requireDefined(accepted.comments)[0]).toMatchObject({
      suggestion: 'first',
      state: 'resolved',
      resolvedBy: 'alex',
      decision: { decision: 'accept', suggestion: 'first', by: 'alex' },
    });
    expect(original.comments).toBeUndefined();
  });
});

it('SE-REVIEW-2.1: reordering JSON fields neither proposes a change nor invalidates a cell or structural decision', () => {
  const base = createWorkbook([['10']]);
  base.worksheets[0].formats = { A1: { kind: 'number', decimals: 2 } };
  const equivalent = copyWorkbook(base);
  equivalent.worksheets[0].formats = { A1: { decimals: 2, kind: 'number' } };
  const proposal = (proposed: typeof base) =>
    proposeWorkbookChange(base, { proposed, summary: 'Review change' }, stamp('p'));
  expect(proposal(equivalent).suggestions).toBeUndefined();
  const renamed = copyWorkbook(base);
  renamed.worksheets[0].name = 'Data';
  for (const edited of [renamed, writeCells(base, [['12']], { sheetId: 'sheet-1', x: 0, y: 0 })]) {
    const suggested = proposal(edited);
    suggested.worksheets[0].formats = equivalent.worksheets[0].formats;
    const accepted = decideSuggestion(
      suggested,
      { id: 'p', decision: 'accepted' },
      stamp('accept'),
    );
    expect(accepted.worksheets[0]).toMatchObject(edited.worksheets[0]);
  }
});

describe('SE-REVIEW-8.1: bounded proposal data', () => {
  const source = createWorkbook([['1']]);
  const proposal = () =>
    proposeWorkbookChange(
      source,
      {
        proposed: writeCells(source, [['12345']], { sheetId: 'sheet-1', x: 0, y: 0 }),
        summary: 'Edit',
      },
      stamp('proposal'),
    );

  it('uses the host cell-text limit for both proposed values, the digit budget for canonical inputs and the cell limit for both structural snapshots', () => {
    const review = proposal();
    expect(() => assertWorkbook(review, { maxCellLength: 4 })).toThrow();
    const change = requireDefined(review.suggestions)[0].changes[0];
    change.before = '12345';
    change.after = '2';
    expect(() => assertWorkbook(review, { maxCellLength: 4 })).toThrow();
    change.before = '1';
    change.afterInputValue = {
      kind: 'number',
      numerator: '12345',
      denominator: '1',
      approximate: false,
    };
    // The canonical input has its own digit budget, not the cell-text limit.
    expect(() => assertWorkbook(review, { maxCellLength: 4 })).not.toThrow();
    change.afterInputValue = {
      kind: 'number',
      numerator: '9'.repeat(10_001),
      denominator: '1',
      approximate: false,
    };
    expect(() => assertWorkbook(review)).toThrow();
    expect(() => assertWorkbook(review, { maxIntegerDigits: 10_001 })).not.toThrow();
    expect(() => assertWorkbook(review, { maxIntegerDigits: 10 })).toThrow();
    const suggestion = requireDefined(review.suggestions)[0];
    suggestion.changes = [];
    const bigger = createWorkbook([['1', '2']]).worksheets;
    for (const [before, after] of [
      [source.worksheets, bigger],
      [bigger, source.worksheets],
    ]) {
      suggestion.structure = { before, after };
      expect(() => assertWorkbook(review, { maxCells: 1 })).toThrow();
      expect(() => assertWorkbook(review, { maxCells: 2 })).not.toThrow();
    }
  });

  it('rejects malformed optional decision metadata but accepts older records with no metadata', () => {
    const review = proposal();
    const suggestion = requireDefined(review.suggestions)[0];
    suggestion.status = 'rejected';
    expect(() => assertWorkbook(review)).not.toThrow();
    suggestion.decidedAt = 'not a date';
    expect(() => assertWorkbook(review)).toThrow();
    delete suggestion.decidedAt;
    suggestion.decidedBy = { id: '', name: 'Unknown' };
    expect(() => assertWorkbook(review)).toThrow();
  });
});

it('SE-REVIEW-1.1: rejects invalid comments at the edit that creates them', () => {
  const base = createWorkbook();
  const long = 'x'.repeat(50_001);
  const thread = addWorkbookComment(base, 'Opening', stamp('thread'));
  expect(() => addWorkbookComment(base, long, stamp('long'))).toThrow('comment entry');
  expect(() => replyToComment(thread, { id: 'thread', text: 'Reply' }, stamp('thread'))).toThrow(
    'comment thread',
  );
  expect(() =>
    editCommentEntry(
      thread,
      { threadId: 'thread', postId: 'thread' },
      {
        actorId: alex.id,
        text: long,
        time: stamp('edit').time,
      },
    ),
  ).toThrow('comment entry');
  expect(thread.comments?.[0].entries).toHaveLength(1);
});

it('SE-REVIEW-2.1: exact values, formatting and bulk proposals share the same per-cell reservation', () => {
  const base = createWorkbook([['0.3', 'open']]);
  const candidate = copyWorkbook(base);
  const exact = { kind: 'number' as const, numerator: '1', denominator: '3', approximate: false };
  candidate.worksheets[0].inputValues = { A1: exact };
  const first = proposeWorkbookChange(
    base,
    { proposed: candidate, summary: 'Exact' },
    stamp('first'),
  );
  const format = copyWorkbook(first);
  format.worksheets[0].formats = { A1: { kind: 'percent' } };
  const bulk = writeCells(first, [['4', 'other']], { sheetId: 'sheet-1', x: 0, y: 0 });
  for (const next of [format, bulk])
    expect(() =>
      proposeWorkbookChange(first, { proposed: next, summary: 'Amend' }, stamp('second', morgan)),
    ).toThrow('sheet-1!A1');
  expect(first.suggestions?.[0].changes[0].afterInputValue).toEqual(exact);
  expect(first.suggestions).toHaveLength(1);
  const decided = decideSuggestion(first, { id: 'first', decision: 'rejected' }, stamp('decided'));
  expect(
    proposeWorkbookChange(decided, { proposed: bulk, summary: 'New' }, stamp('later', morgan))
      .suggestions,
  ).toHaveLength(2);
});

it.each(['row', 'column'] as const)(
  'SE-REVIEW-2.1: preserves proposed %s IDs and detaches the recorded command',
  (axis) => {
    const source = createWorkbook([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    source.worksheets[0].rowIds = ['r1', 'r2'];
    source.worksheets[0].columnIds = ['c1', 'c2'];
    const operation = {
      sheetId: 'sheet-1',
      change: { axis, kind: 'insert' as const, index: 1, count: 1 },
    };
    const proposed = changeWorkbookStructure(source, operation.sheetId, {
      ...operation.change,
      ids: ['planned'],
    });
    const review = proposeWorkbookChange(
      source,
      { proposed, operation, summary: 'Insert' },
      stamp('s'),
    );
    operation.change.index = 0;
    // oxlint-disable-next-line unicorn/prefer-structured-clone -- a JSON round trip, as storage and transport do
    const stored = JSON.parse(JSON.stringify(review));
    const accepted = decideSuggestion(
      stored,
      { id: 's', decision: 'accepted', idFactory: () => 'regenerated' },
      stamp('a'),
    );
    expect(accepted.worksheets).toEqual(proposed.worksheets);
  },
);

it('SE-REVIEW-2.1: rejects oversized suggestion discussions and invalid decision timestamps at the command', () => {
  const source = createWorkbook([['old']]);
  const proposed = createWorkbook([['new']]);
  const suggest = (summary: string) =>
    proposeWorkbookChange(source, { proposed, summary }, stamp('s'));
  expect(() => suggest('x'.repeat(50_001))).toThrow('comment entry');
  const review = suggest('Edit');
  expect(() =>
    decideSuggestion(
      review,
      { id: 's', decision: 'rejected' },
      { ...stamp('decision'), time: 'unknown' },
    ),
  ).toThrow();
  expect(review.suggestions?.[0].status).toBe('pending');
});

it('SE-REVIEW-2.1: rejects a valid workbook edit that exceeds the per-proposal cell limit', () => {
  const source = createWorkbook();
  const proposed = createWorkbook(Array.from({ length: 16_667 }, () => ['x', 'y', 'z']));
  expect(() =>
    proposeWorkbookChange(source, { proposed, summary: 'Bulk update' }, stamp('bulk')),
  ).toThrow('Invalid suggestion');
  expect(source.suggestions).toBeUndefined();
});

it('SE-REVIEW-2.1: retains proposal ordering for metadata, surviving values and removed values', () => {
  const source = createWorkbook([
    ['old', 'removed'],
    ['old', 'styled'],
    ['formatted', 'old'],
  ]);
  source.worksheets[0].style = { B2: 'font-weight: bold' };
  const proposed = copyWorkbook(source);
  proposed.worksheets[0].data = [['new'], ['new', 'new'], ['new', 'new']];
  proposed.worksheets[0].formats = { A3: { kind: 'percent' } };
  const change = proposeWorkbookChange(
    source,
    { proposed, summary: 'Values and styles' },
    stamp('ordered'),
  );
  expect(change.suggestions?.[0].changes.map((c) => c.address)).toEqual([
    'B2',
    'A3',
    'A1',
    'A2',
    'B3',
    'B1',
  ]);
});

it('SE-REVIEW-7.1: reserves actual cells across sheets and releases deleted anchors while reading legacy overlaps', () => {
  const base = createWorkbook([['old', 'gap', 'old']]);
  base.worksheets.push({ id: 'other', name: 'Other', data: [['old']] });
  const proposed = copyWorkbook(base);
  proposed.worksheets[0].data[0] = ['new', 'gap', 'new'];
  proposed.worksheets[1].data[0] = ['new'];
  const first = proposeWorkbookChange(base, { proposed, summary: 'Three cells' }, stamp('first'));
  const add = (book: typeof base, sheetId: string, x: number) =>
    proposeWorkbookChange(
      book,
      { proposed: writeCells(book, [['update']], { sheetId, x, y: 0 }), summary: 'Update' },
      stamp('second', morgan),
    );
  expect(() => add(first, 'other', 0)).toThrow('other!A1');
  expect(add(first, 'sheet-1', 1).suggestions).toHaveLength(2);
  const legacy = copyWorkbook(first),
    one = requireDefined(legacy.suggestions)[0];
  one.changes[0].address = '$a$1';
  requireDefined(legacy.suggestions).push({
    ...structuredClone(one),
    id: 'legacy',
    commentThreadId: undefined,
  });
  expect(() => assertWorkbook(legacy)).not.toThrow();
  const resolved = decideSuggestion(legacy, { id: 'first', decision: 'rejected' }, stamp('decide'));
  expect(() => add(resolved, 'sheet-1', 0)).toThrow('Reply in its discussion');
  requireDefined(resolved.suggestions)[1].outdated = true;
  expect(add(resolved, 'sheet-1', 0).suggestions).toHaveLength(3);
});

it('SE-REVIEW-7.1: the first reply repairs a missing legacy discussion and later replies reuse it', () => {
  const source = createWorkbook([['old']]);
  const pending = proposeWorkbookChange(
    source,
    { proposed: createWorkbook([['new']]), summary: 'Edit' },
    stamp('s'),
  );
  delete pending.comments;
  const repaired = replyToSuggestion(
    pending,
    { id: 's', text: 'Keep this original' },
    stamp('reply', morgan),
  );
  const suggestion = requireDefined(repaired.suggestions)[0];
  expect(repaired.comments?.[0]).toMatchObject({
    id: suggestion.commentThreadId,
    range: 'A1',
    suggestion: 's',
    entries: [{ author: morgan.id, text: 'Keep this original' }],
  });
  delete suggestion.commentThreadId;
  const second = replyToSuggestion(repaired, { id: 's', text: 'Acknowledged' }, stamp('reply2'));
  expect(second.comments).toHaveLength(1);
  expect(second.comments?.[0].entries).toHaveLength(2);
  expect(second.suggestions?.[0].commentThreadId).toBe(second.comments?.[0].id);
  expect(
    decideSuggestion(second, { id: 's', decision: 'rejected' }, stamp('decision')).comments?.[0]
      .state,
  ).toBe('resolved');
});

it('SE-REVIEW-7.1: deleting the last post retains a legacy suggestion’s discussion ID for the next reply', () => {
  const base = createWorkbook([['old']]);
  const started = proposeWorkbookChange(
    base,
    { proposed: createWorkbook([['new']]), summary: 'Change' },
    stamp('s'),
  );
  const original = requireDefined(started.comments)[0];
  delete requireDefined(started.suggestions)[0].commentThreadId;
  const empty = deleteCommentEntry(
    started,
    { threadId: original.id, postId: original.entries[0].id },
    alex.id,
  );
  expect(empty.comments).toHaveLength(0);
  const restored = replyToSuggestion(
    empty,
    { id: 's', text: 'Next reply' },
    stamp('reply', morgan),
  );
  expect(restored.comments?.[0]).toMatchObject({
    id: original.id,
    suggestion: 's',
    entries: [{ author: morgan.id }],
  });
});
