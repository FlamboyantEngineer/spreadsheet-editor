import { describe, expect, it } from 'vitest';
import { commandOperations } from '../editor/command-operations.js';
import {
  applyWorkbookOperations,
  applyWorkbookTransaction,
  createWorkbookOperationBinding,
  initializeWorkbookIdentities,
  WorkbookOperationConflict,
} from './apply-operations.js';
import { mergeSelection } from './editing.js';
import { materializeWorksheetExtent } from './extent.js';
import {
  annotationOperation,
  changeWorkbookStructureWithOperations,
  collectCellOperations,
  geometryOperation,
  invertWorkbookOperations,
  sheetOperation,
  writeCellsWithOperations,
} from './operations.js';
import { requireDefined } from './require-defined.js';
import {
  addComment,
  decideSuggestion,
  proposeWorkbookChange,
  replyToComment,
  replyToSuggestion,
  updateComment,
} from './review.js';
import { deleteWorksheet, renameWorksheet } from './structure.js';
import { copyWorkbook, createWorkbook } from './workbook.js';

const base = () => {
  const workbook = materializeWorksheetExtent(
    createWorkbook([
      ['1', '2'],
      ['3', '4'],
    ]),
    'sheet-1',
    [2, 2],
  );
  workbook.worksheets[0].rowIds = ['row-1', 'row-2'];
  workbook.worksheets[0].columnIds = ['column-1', 'column-2'];
  return workbook;
};
const stamp = (id: string) => ({ id, time: '2026-01-01T00:00:00Z', actor: { id, name: id } });
describe('SE-HOST-1.1: atomic serialized operation application', () => {
  it('preserves concurrent cells and per-actor inverse without changing canonical numeric inputs', () => {
    const initial = base();
    initial.worksheets[0].inputValues = {
      A1: { kind: 'number', numerator: '1', denominator: '3', approximate: false },
    };
    const first = writeCellsWithOperations(initial, [['first']], {
      sheetId: 'sheet-1',
      x: 0,
      y: 0,
    });
    const second = writeCellsWithOperations(initial, [['second']], {
      sheetId: 'sheet-1',
      x: 1,
      y: 0,
    });
    const shared = applyWorkbookOperations(
      applyWorkbookOperations(initial, first.operations),
      second.operations,
    );
    expect(shared.worksheets[0].data[0]).toEqual(['first', 'second']);
    const undone = applyWorkbookOperations(shared, invertWorkbookOperations(first.operations));
    expect(undone.worksheets[0].data[0]).toEqual(['1', 'second']);
    expect(undone.worksheets[0].inputValues?.A1?.denominator).toBe('3');
    expect(initial.worksheets[0].data[0]).toEqual(['1', '2']);
  });
  it('rebases same-row inserts, deletes only targeted identities and follows surviving cells', () => {
    const initial = base();
    const a = changeWorkbookStructureWithOperations(
      initial,
      { sheetId: 'sheet-1' },
      {
        axis: 'row',
        kind: 'insert',
        index: 1,
        count: 1,
        ids: ['a'],
      },
    );
    const b = changeWorkbookStructureWithOperations(
      initial,
      { sheetId: 'sheet-1' },
      {
        axis: 'row',
        kind: 'insert',
        index: 1,
        count: 1,
        ids: ['b'],
      },
    );
    const cell = writeCellsWithOperations(initial, [['survives']], {
      sheetId: 'sheet-1',
      x: 1,
      y: 1,
    });
    let shared = applyWorkbookOperations(
      applyWorkbookOperations(initial, a.operations),
      b.operations,
    );
    shared = applyWorkbookOperations(shared, cell.operations);
    expect(shared.worksheets[0].rowIds?.slice(0, 4)).toEqual([
      requireDefined(initial.worksheets[0].rowIds)[0],
      'a',
      'b',
      requireDefined(initial.worksheets[0].rowIds)[1],
    ]);
    expect(shared.worksheets[0].data[3][1]).toBe('survives');
    const deletion = changeWorkbookStructureWithOperations(
      initial,
      { sheetId: 'sheet-1' },
      {
        axis: 'row',
        kind: 'delete',
        index: 1,
        count: 1,
      },
    );
    expect(() =>
      applyWorkbookTransaction(shared, {
        transactionId: 'stale-delete',
        source: 'user',
        baseline: initial,
        operations: deletion.operations,
      }),
    ).toThrow('modified-line');
    shared = applyWorkbookOperations(shared, deletion.operations);
    expect(shared.worksheets[0].rowIds).toContain('a');
    expect(shared.worksheets[0].rowIds).toContain('b');
    expect(() => applyWorkbookOperations(shared, cell.operations)).toThrow(
      WorkbookOperationConflict,
    );
  });
  it('merges simultaneous same-thread replies and reaction membership; inverse preserves the other actor', () => {
    const initial = addComment(
      base(),
      { sheetId: 'sheet-1', range: 'A1', text: 'start' },
      stamp('thread'),
    );
    const a = replyToComment(initial, { id: 'thread', text: 'a' }, stamp('a'));
    const b = replyToComment(initial, { id: 'thread', text: 'b' }, stamp('b'));
    const reactionA = updateComment(a, 'thread', (thread) => {
      thread.entries[0].reactions = { '+1': ['a'] };
    });
    const reactionB = updateComment(b, 'thread', (thread) => {
      thread.entries[0].reactions = { '+1': ['b'] };
    });
    const opA = annotationOperation(initial, reactionA),
      opB = annotationOperation(initial, reactionB);
    const shared = applyWorkbookOperations(applyWorkbookOperations(initial, [opA]), [opB]);
    expect(requireDefined(shared.comments)[0].entries.map((entry) => entry.id)).toEqual([
      'thread',
      'a',
      'b',
    ]);
    expect(requireDefined(shared.comments)[0].entries[0].reactions).toEqual({ '+1': ['a', 'b'] });
    const undone = applyWorkbookOperations(shared, invertWorkbookOperations([opA]));
    expect(requireDefined(undone.comments)[0].entries.map((entry) => entry.id)).toEqual([
      'thread',
      'b',
    ]);
    expect(requireDefined(undone.comments)[0].entries[0].reactions).toEqual({ '+1': ['b'] });
  });
  it('merges independent geometry fields and rejects competing fields/order without partial application', () => {
    const initial = base();
    initial.worksheets[0].columns = [{ width: 80 }, { width: 90 }];
    const a = copyWorkbook(initial),
      b = copyWorkbook(initial);
    requireDefined(a.worksheets[0].columns)[0].width = 100;
    requireDefined(b.worksheets[0].columns)[1].width = 120;
    const shared = applyWorkbookOperations(
      applyWorkbookOperations(initial, [geometryOperation(initial.worksheets[0], a.worksheets[0])]),
      [geometryOperation(initial.worksheets[0], b.worksheets[0])],
    );
    expect(shared.worksheets[0].columns).toEqual([{ width: 100 }, { width: 120 }]);
    const stale = copyWorkbook(initial);
    requireDefined(stale.worksheets[0].columns)[0].width = 150;
    const cell = writeCellsWithOperations(initial, [['must rollback']], {
      sheetId: 'sheet-1',
      x: 0,
      y: 0,
    });
    expect(() =>
      applyWorkbookOperations(shared, [
        ...cell.operations,
        geometryOperation(initial.worksheets[0], stale.worksheets[0]),
      ]),
    ).toThrow(WorkbookOperationConflict);
    expect(shared.worksheets[0].data[0][0]).toBe('1');
    const sheets = base();
    sheets.worksheets.push(
      { id: 'two', name: 'Two', data: [['']] },
      { id: 'three', name: 'Three', data: [['']] },
    );
    const reordered = copyWorkbook(sheets);
    reordered.worksheets.reverse();
    const op = sheetOperation({ kind: 'sheet-reorder' }, sheets, reordered);
    const latest = copyWorkbook(sheets);
    [latest.worksheets[0], latest.worksheets[1]] = [latest.worksheets[1], latest.worksheets[0]];
    expect(() => applyWorkbookOperations(latest, [op])).toThrow(WorkbookOperationConflict);
  });
  it('rejects conflicting suggestion decisions atomically while retaining unrelated decisions', () => {
    const initial = base();
    initial.suggestions = ['a', 'b'].map((id) => ({
      id,
      author: stamp(id).actor,
      createdAt: stamp(id).time,
      status: 'pending',
      changes: [],
      summary: id,
    }));
    const a = copyWorkbook(initial),
      b = copyWorkbook(initial),
      competing = copyWorkbook(initial);
    requireDefined(a.suggestions)[0].status = 'accepted';
    requireDefined(b.suggestions)[1].status = 'rejected';
    requireDefined(competing.suggestions)[0].status = 'rejected';
    const shared = applyWorkbookOperations(
      applyWorkbookOperations(initial, [annotationOperation(initial, a)]),
      [annotationOperation(initial, b)],
    );
    expect(requireDefined(shared.suggestions).map((suggestion) => suggestion.status)).toEqual([
      'accepted',
      'rejected',
    ]);
    expect(() =>
      applyWorkbookOperations(shared, [annotationOperation(initial, competing)]),
    ).toThrow(WorkbookOperationConflict);
  });
  it('rejects stale positional layout and anchors after structure; retries identified cells safely', () => {
    const initial = base();
    const inserted = changeWorkbookStructureWithOperations(
      initial,
      { sheetId: 'sheet-1' },
      {
        axis: 'column',
        kind: 'insert',
        index: 0,
        count: 1,
        ids: ['new-column'],
      },
    );
    const shared = applyWorkbookOperations(initial, inserted.operations);
    const geometry = copyWorkbook(initial);
    geometry.worksheets[0].columns = [{ width: 180 }];
    const safe = writeCellsWithOperations(initial, [['safe']], { sheetId: 'sheet-1', x: 1, y: 1 });
    const context = {
      transactionId: 'layout',
      source: 'user' as const,
      baseline: initial,
      operations: [
        ...safe.operations,
        geometryOperation(initial.worksheets[0], geometry.worksheets[0]),
      ],
    };
    expect(() => applyWorkbookTransaction(shared, context)).toThrow('structural-baseline');
    expect(shared.worksheets[0].data[1][2]).toBe('4');
    expect(
      applyWorkbookTransaction(shared, { ...context, operations: safe.operations }).worksheets[0]
        .data[1][2],
    ).toBe('safe');
    const annotated = addComment(
      initial,
      { sheetId: 'sheet-1', range: 'A1', text: 'position' },
      stamp('new-thread'),
    );
    expect(() =>
      applyWorkbookTransaction(shared, {
        ...context,
        operations: [annotationOperation(initial, annotated)],
      }),
    ).toThrow('structural-comment-baseline');
  });
  it('keeps bounded ID receipts across provider replacement and rejects duplicates before commit', () => {
    let shared = initializeWorkbookIdentities(createWorkbook([['original']]));
    const initial = copyWorkbook(shared);
    const durable = new Set<string>();
    let commits = 0;
    const binding = createWorkbookOperationBinding(
      {
        getSnapshot: () => shared,
        hasTransaction: (id) => durable.has(id),
        commit: (next, transaction) => {
          shared = next;
          durable.add(transaction.transactionId);
          commits++;
        },
      },
      { rememberTransactions: 1 },
    );
    const edit = writeCellsWithOperations(initial, [['accepted']], {
      sheetId: 'sheet-1',
      x: 0,
      y: 0,
    });
    const transaction = {
      transactionId: 'one',
      source: 'user' as const,
      baseline: initial,
      operations: edit.operations,
    };
    binding.applyTransaction(edit.workbook, transaction);
    expect(() => binding.applyTransaction(edit.workbook, transaction)).toThrow('transaction-id');
    // Provider reconnect/replacement leaves this host-owned applier intact.
    expect(commits).toBe(1);
    const changed = writeCellsWithOperations(shared, [['newer']], {
      sheetId: 'sheet-1',
      x: 0,
      y: 0,
    });
    binding.applyTransaction(changed.workbook, {
      ...transaction,
      baseline: shared,
      transactionId: 'two',
      operations: changed.operations,
    });
    expect(() => binding.applyTransaction(edit.workbook, transaction)).toThrow('transaction-id');
    expect(commits).toBe(2);
    expect(shared.worksheets[0].data[0][0]).toBe('newer');
  });
  it('restores deleted-line geometry and merges through semantic inverses', () => {
    const initial = base();
    initial.worksheets[0].rows = { '0': { height: 31 }, '1': { height: 47 } };
    initial.worksheets[0].columns = [{ width: 91 }, { width: 137 }];
    initial.worksheets[0].mergeCells = { A1: [2, 2] };
    for (const axis of ['row', 'column'] as const) {
      const removed = changeWorkbookStructureWithOperations(
        initial,
        { sheetId: 'sheet-1' },
        {
          axis,
          kind: 'delete',
          index: 0,
          count: 1,
        },
      );
      const restored = applyWorkbookOperations(
        removed.workbook,
        invertWorkbookOperations(removed.operations),
      );
      expect(restored.worksheets[0].rows).toEqual(initial.worksheets[0].rows);
      expect(restored.worksheets[0].columns).toEqual(initial.worksheets[0].columns);
      expect(restored.worksheets[0].mergeCells).toEqual(initial.worksheets[0].mergeCells);
      expect(restored.worksheets[0].data).toEqual(initial.worksheets[0].data);
    }
  });
  it('rejects a stale rename whose baseline lacks a concurrently introduced reference', () => {
    const initial = base();
    initial.worksheets.push({ id: 'other', name: 'Other', data: [['']] });
    const renamed = renameWorksheet(initial, 'sheet-1', 'Renamed');
    const latest = copyWorkbook(initial);
    latest.worksheets[1].data[0][0] = "='Sheet1'!A1";
    expect(() =>
      applyWorkbookTransaction(latest, {
        transactionId: 'rename',
        source: 'user',
        baseline: initial,
        operations: commandOperations(initial, renamed),
      }),
    ).toThrow('referential-rename-baseline');
    expect(latest.worksheets[0].name).toBe('Sheet1');
    const applied = applyWorkbookTransaction(initial, {
      transactionId: 'rename',
      source: 'user',
      baseline: initial,
      operations: commandOperations(initial, renamed),
    });
    expect(applied.worksheets[0].name).toBe('Renamed');
    const staleFormula = writeCellsWithOperations(initial, [["='Sheet1'!A1"]], {
      sheetId: 'other',
      x: 0,
      y: 0,
    });
    expect(() =>
      applyWorkbookTransaction(applied, {
        transactionId: 'stale-formula',
        source: 'user',
        baseline: initial,
        operations: staleFormula.operations,
      }),
    ).toThrow('referential-input-baseline');
  });
});

describe('SE-HOST-5.1: concurrent operation conflicts', () => {
  it('treats two different initial canonical overrides as atomic writes', () => {
    const initial = base();
    const first = copyWorkbook(initial);
    const second = copyWorkbook(initial);
    const value = { kind: 'number' as const, numerator: '1', denominator: '2', approximate: false };
    first.worksheets[0].inputValues = { A1: value };
    second.worksheets[0].inputValues = { A1: { ...value, provenance: { catalog: 'v1' } } };
    for (const [current, candidate] of [
      [first, second],
      [second, first],
    ]) {
      const operations = collectCellOperations(initial, candidate);
      expect(() =>
        applyWorkbookTransaction(current, {
          transactionId: 'canonical',
          source: 'user',
          baseline: initial,
          operations,
        }),
      ).toThrow(WorkbookOperationConflict);
      expect(applyWorkbookOperations(candidate, operations)).toEqual(candidate);
    }
  });

  it.each(['row', 'column'] as const)(
    'rejects deleting the last surviving %s after a concurrent deletion',
    (axis) => {
      const initial = base();
      const remove = (index: number) =>
        changeWorkbookStructureWithOperations(
          initial,
          { sheetId: 'sheet-1', materialize: false },
          { axis, kind: 'delete', index, count: 1 },
        );
      const latest = remove(0).workbook;
      const remaining = axis === 'row' ? 'rowIds' : 'columnIds';
      expect(latest.worksheets[0][remaining]).toHaveLength(1);
      expect(() =>
        applyWorkbookTransaction(latest, {
          transactionId: 'last-line',
          source: 'user',
          baseline: initial,
          operations: remove(1).operations,
        }),
      ).toThrow(WorkbookOperationConflict);
      expect(latest.worksheets[0][remaining]).toEqual(initial.worksheets[0][remaining]?.slice(1));
    },
  );
});

it('SE-HOST-5.1: an ordinary edit conflicts with a concurrent canonical override in either order', () => {
  const baseline = base();
  const candidate = copyWorkbook(baseline);
  const exact = { kind: 'number' as const, numerator: '1', denominator: '3', approximate: false };
  candidate.worksheets[0].inputValues = { A1: exact };
  const ordinary = writeCellsWithOperations(baseline, [['4']], {
    sheetId: 'sheet-1',
    x: 0,
    y: 0,
  }).workbook;
  for (const [current, incoming] of [
    [ordinary, candidate],
    [candidate, ordinary],
  ]) {
    expect(() =>
      applyWorkbookTransaction(current, {
        transactionId: 'same-input',
        source: 'user',
        baseline,
        operations: collectCellOperations(baseline, incoming),
      }),
    ).toThrow(WorkbookOperationConflict);
  }
  const styled = copyWorkbook(baseline);
  styled.worksheets[0].style = { A1: 'font-weight: bold' };
  const combined = applyWorkbookOperations(candidate, collectCellOperations(baseline, styled));
  expect(combined.worksheets[0]).toMatchObject({
    style: styled.worksheets[0].style,
    inputValues: { A1: exact },
  });
});

it('SE-HOST-5.1: reserves an in-flight ID across a synchronous commit and releases it on failure', () => {
  const baseline = base();
  const transaction = {
    transactionId: 'reentrant',
    source: 'user' as const,
    baseline,
    operations: [],
  };
  let commits = 0;
  const binding = createWorkbookOperationBinding({
    getSnapshot: () => baseline,
    commit: () => {
      commits++;
      if (commits === 1) throw new Error('retry');
      if (commits === 2)
        expect(() => binding.applyTransaction(baseline, transaction)).toThrow('transaction-id');
    },
  });
  expect(() => binding.applyTransaction(baseline, transaction)).toThrow('retry');
  expect(binding.applyTransaction(baseline, transaction)).toEqual(baseline);
  expect(() => binding.applyTransaction(baseline, transaction)).toThrow('transaction-id');
  expect(commits).toBe(2);
});

it.each(['row', 'column'] as const)(
  'SE-HOST-5.1: first-time %s identities protect concurrent edits on a deleted line',
  (axis) => {
    const baseline = createWorkbook([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    const deleted = changeWorkbookStructureWithOperations(
      baseline,
      { sheetId: 'sheet-1', materialize: false },
      { axis, kind: 'delete', index: 0, count: 1 },
    );
    const ctx = {
      baseline,
      source: 'user' as const,
      transactionId: 'delete',
      operations: deleted.operations,
    };
    const write = (x: number, y: number) =>
      writeCellsWithOperations(baseline, [['peer']], { sheetId: 'sheet-1', x, y }).workbook;
    const conflict = write(0, 0);
    expect(() => applyWorkbookTransaction(conflict, ctx)).toThrow('modified-line');
    expect(conflict.worksheets[0].data[0][0]).toBe('peer');
    const compatible = write(1, 1);
    expect(applyWorkbookTransaction(compatible, ctx).worksheets[0].data.flat()).toContain('peer');
  },
);

it('SE-REVIEW-7.1: simultaneous intersecting proposals reject atomically and disjoint proposals rebase', () => {
  const baseline = base();
  const proposal = (reviewer: string, x: number, values: string[]) =>
    proposeWorkbookChange(
      baseline,
      {
        proposed: writeCellsWithOperations(baseline, [values], { sheetId: 'sheet-1', x, y: 0 })
          .workbook,
        summary: 'Change',
      },
      stamp(reviewer),
    );
  const first = proposal('one', 0, ['first']),
    bulk = proposal('two', 0, ['second', 'third']);
  const tx = (workbook: typeof baseline) => ({
    baseline,
    transactionId: 'submit',
    source: 'user' as const,
    operations: [annotationOperation(baseline, workbook)],
  });
  for (const [current, incoming] of [
    [first, bulk],
    [bulk, first],
  ]) {
    expect(() => applyWorkbookTransaction(current, tx(incoming))).toThrow(
      'Reply in its discussion',
    );
    expect(current.suggestions).toHaveLength(1);
    expect(current.comments).toHaveLength(1);
  }
  const separate = applyWorkbookTransaction(first, tx(proposal('three', 1, ['independent'])));
  expect(separate.suggestions?.map((s) => s.id)).toEqual(['one', 'three']);
});

it('SE-REVIEW-7.1: live submissions preserve pending proposals while raw journal replay reproduces legacy history', () => {
  const original = createWorkbook([['old']]);
  const propose = (id: string, value: string) =>
    proposeWorkbookChange(
      original,
      { proposed: createWorkbook([[value]]), summary: 'Change' },
      stamp(id),
    );
  const first = propose('one', 'first'),
    second = propose('two', 'second');
  const duplicate = copyWorkbook(first);
  duplicate.suggestions = [...(first.suggestions ?? []), ...(second.suggestions ?? [])];
  duplicate.comments = [...(first.comments ?? []), ...(second.comments ?? [])];
  const withReply = replyToSuggestion(first, { id: 'one', text: 'Discuss' }, stamp('peer'));
  const decision = decideSuggestion(first, { id: 'one', decision: 'rejected' }, stamp('author'));
  const accepted = decideSuggestion(first, { id: 'one', decision: 'accepted' }, stamp('author'));
  for (const source of ['user', 'host-command', 'undo', 'redo'] as const) {
    const submit = (operations: ReturnType<typeof annotationOperation>[]) =>
      applyWorkbookTransaction(withReply, {
        baseline: first,
        transactionId: 'live',
        source,
        operations,
      });
    for (const workbook of [original, propose('one', 'amended'), duplicate])
      expect(() => submit([annotationOperation(first, workbook)])).toThrow(
        'Reply in its discussion',
      );
    expect(submit([annotationOperation(first, decision)]).suggestions?.[0].status).toBe('rejected');
    const acceptedWithReply = submit(commandOperations(first, accepted));
    expect(acceptedWithReply.worksheets[0].data[0][0]).toBe('first');
    expect(acceptedWithReply.comments?.[0].entries).toHaveLength(2);
    expect(withReply.comments?.[0].entries).toHaveLength(2);
  }
  for (const workbook of [original, propose('one', 'amended'), duplicate]) {
    const operations = [annotationOperation(first, workbook)];
    const replay = applyWorkbookOperations(first, operations);
    expect(replay).toEqual(workbook);
    const inverse = invertWorkbookOperations(operations);
    const restored = applyWorkbookOperations(replay, inverse);
    expect(restored).toEqual(first);
    expect(applyWorkbookOperations(restored, invertWorkbookOperations(inverse))).toEqual(workbook);
  }
});

it('SE-HOST-5.1: legacy deletion detects a blank-string edit and a changed merge on the opposite axis', () => {
  const baseline = createWorkbook([
    [null, 1, 2],
    [3, 4, 5],
  ]);
  const target = { sheetId: 'sheet-1', range: { x1: 0, y1: 0, x2: 1, y2: 0 } };
  const merged = mergeSelection(baseline, target);
  const deleted = changeWorkbookStructureWithOperations(
    merged,
    { sheetId: target.sheetId, materialize: false },
    { axis: 'row', kind: 'delete', index: 0, count: 1 },
  );
  const tx = {
    baseline: merged,
    transactionId: 'legacy',
    source: 'user' as const,
    operations: deleted.operations,
  };
  const empty = writeCellsWithOperations(merged, [['']], {
    sheetId: target.sheetId,
    x: 0,
    y: 0,
  }).workbook;
  const extended = mergeSelection(merged, { ...target, range: { ...target.range, x2: 2 } });
  for (const current of [empty, extended])
    expect(() => applyWorkbookTransaction(current, tx)).toThrow('modified-line');
});

it('SE-REVIEW-7.1: live structure history can restore a proposal’s formula references while preserving its authored value', () => {
  const original = createWorkbook([['old']]);
  original.worksheets.push({ id: 'other', name: 'Other', data: [[1]] });
  const makeProposal = (value: string) =>
    proposeWorkbookChange(
      original,
      {
        proposed: writeCellsWithOperations(original, [[value]], { sheetId: 'sheet-1', x: 0, y: 0 })
          .workbook,
        summary: 'Edit',
      },
      stamp('one'),
    );
  const first = makeProposal('=Other!A1*2');
  const removed = deleteWorksheet(first, 'other');
  const ops = commandOperations(first, removed);
  const run = (baseline: typeof original, operations: typeof ops, source: 'user' | 'undo') =>
    applyWorkbookTransaction(baseline, { baseline, source, operations, transactionId: 'sheet' });
  expect(run(first, ops, 'user')).toEqual(removed);
  expect(run(removed, invertWorkbookOperations(ops), 'undo')).toEqual(first);
  const rename = commandOperations(first, renameWorksheet(first, 'other', 'Renamed'));
  const amendment = annotationOperation(first, makeProposal('=Other!A1*7'));
  expect(() => run(first, [...rename, amendment], 'user')).toThrow('Reply in its discussion');
});
