import { describe, expect, it, vi } from 'vitest';
import { commandOperations } from '../editor/command-operations.js';
import {
  applyWorkbookOperations,
  applyWorkbookTransaction,
  initializeWorkbookIdentities,
} from './apply-operations.js';
import { formatCells, mergeSelection, writeCells } from './editing.js';
import {
  changeWorkbookStructureWithOperations,
  collectCellOperations,
  geometryOperation,
  invertWorkbookOperations,
  mergeOperation,
  type WorkbookCommandResult,
  writeCellsWithOperations,
} from './operations.js';
import {
  addComment,
  decideSuggestionWithOperations,
  proposeWorkbookChange,
  replyToComment,
} from './review.js';
import { deleteWorksheet, type StructureChange } from './structure.js';
import { createWorkbook, type Workbook } from './workbook.js';

const stamp = (id: string) => ({ id, time: '2026-01-01T00:00:00Z', actor: { id, name: id } });
const idFactory = () => {
  let sequence = 0;
  return (kind: string) => `${kind}-${++sequence}`;
};
const sheetId = 'sheet-1';
const range = { x1: 1, y1: 1, x2: 2, y2: 2 };
const format = { properties: { 'font-weight': 'bold' } };

function roundtrip(before: Workbook, command: WorkbookCommandResult) {
  const replay = applyWorkbookOperations(before, command.operations);
  expect(replay).toStrictEqual(command.workbook);
  expect(
    applyWorkbookOperations(replay, invertWorkbookOperations(command.operations)),
  ).toStrictEqual(before);
}

describe('SE-HOST-MODEL-2.1: exact semantic operation round trips', () => {
  it('emits no cell patches for equivalent metadata in a different key order', () => {
    const before = createWorkbook([['5']]);
    before.worksheets[0].formats = { A1: { kind: 'number', decimals: 1 } };
    const after = structuredClone(before);
    after.worksheets[0].formats = { A1: { decimals: 1, kind: 'number' } };
    expect(collectCellOperations(before, after)).toEqual([]);
    expect(collectCellOperations(before, after, new Map([[sheetId, ['A1']]]))).toEqual([]);
  });

  it('rejects an out-of-range deletion before recording operations and preserves the last line', () => {
    const before = createWorkbook([['first'], ['second'], ['last']]);
    const target = { sheetId, materialize: false, idFactory: idFactory() };
    const remove = { axis: 'row', kind: 'delete', index: 1, count: 99 } as const;
    expect(() => changeWorkbookStructureWithOperations(before, target, remove)).toThrow(RangeError);
    expect(before.worksheets[0].data).toEqual([['first'], ['second'], ['last']]);
    const valid = changeWorkbookStructureWithOperations(before, target, {
      ...remove,
      index: 0,
      count: 3,
    });
    expect(valid.workbook.worksheets[0].data).toEqual([['last']]);
    roundtrip(before, valid);
  });

  it('shrinks a fully frozen identified sheet and restores the frozen columns on undo', () => {
    const before = createWorkbook([['first', 'second', 'last']]);
    Object.assign(before.worksheets[0], {
      minDimensions: [3, 1],
      columnIds: ['a', 'b', 'c'],
      freezeColumns: 3,
    });
    const changed = changeWorkbookStructureWithOperations(
      before,
      { sheetId, materialize: false },
      { axis: 'column', kind: 'delete', index: 1, count: 1 },
    );
    expect(changed.workbook.worksheets[0]).toMatchObject({
      minDimensions: [2, 1],
      freezeColumns: 2,
      data: [['first', 'last']],
    });
    roundtrip(before, changed);
  });

  it('replays extent growth without changing layout and restores absent blanks and optional maps', () => {
    const makeId = idFactory();
    const before = initializeWorkbookIdentities(createWorkbook(), makeId);
    for (const value of ['new', null]) {
      const command = writeCellsWithOperations(before, [[value]], {
        sheetId,
        x: 2,
        y: 2,
        idFactory: makeId,
      });
      expect(command.workbook.worksheets[0].minDimensions).toBeUndefined();
      roundtrip(before, command);
    }
    const unidentified = createWorkbook();
    const styled = formatCells(unidentified, { sheetId, range }, format);
    expect(styled.worksheets[0].data).toEqual(unidentified.worksheets[0].data);
    roundtrip(unidentified, {
      workbook: styled,
      operations: commandOperations(unidentified, styled),
    });
  });

  it('assigns stable identities to formatted, merged and annotated blank cells', () => {
    const makeId = idFactory();
    const before = initializeWorkbookIdentities(createWorkbook(), makeId);
    for (const next of [
      formatCells(before, { sheetId, range, idFactory: makeId }, format),
      mergeSelection(before, { sheetId, range, idFactory: makeId }),
      addComment(
        before,
        { sheetId, range: 'B2:C3', text: 'Check this', idFactory: makeId },
        stamp('comment'),
      ),
    ]) {
      expect(next.worksheets[0].rowIds).toHaveLength(3);
      expect(next.worksheets[0].columnIds).toHaveLength(3);
      roundtrip(before, { workbook: next, operations: commandOperations(before, next) });
    }
  });

  it.each(['insert', 'delete'] as const)(
    'records preparation to %s a row in the implicit viewport',
    (kind) => {
      const makeId = idFactory();
      const before = initializeWorkbookIdentities(createWorkbook([['1', '=A1']]), makeId);
      const command = changeWorkbookStructureWithOperations(
        before,
        { sheetId, idFactory: makeId },
        { axis: 'row', kind, index: 2, count: 1 },
      );
      expect(command.workbook.worksheets[0].minDimensions).toEqual([
        26,
        kind === 'insert' ? 101 : 99,
      ]);
      roundtrip(before, command);
    },
  );

  it('restores a deleted trailing empty row without manufacturing a blank cell', () => {
    const makeId = idFactory();
    const before = initializeWorkbookIdentities(createWorkbook([['1'], [], []]), makeId);
    const command = changeWorkbookStructureWithOperations(
      before,
      { sheetId, idFactory: makeId },
      { axis: 'row', kind: 'delete', index: 2, count: 1 },
    );
    expect(command.workbook.worksheets[0].data).toEqual([['1'], []]);
    roundtrip(before, command);
  });

  it('restores the clipped endpoints of formula ranges and comment anchors', () => {
    const makeId = idFactory();
    const workbook = createWorkbook([['1'], ['2'], ['3', '=SUM(A1:A3)']]);
    workbook.worksheets[0].minDimensions = [2, 3];
    workbook.worksheets.push({
      id: 'other',
      name: 'Other',
      data: [["=SUM('Sheet1'!A1:A3)", 'old']],
    });
    const before = initializeWorkbookIdentities(
      addComment(workbook, { sheetId, range: 'A1:A3', text: 'Check totals' }, stamp('thread')),
      makeId,
    );
    const command = changeWorkbookStructureWithOperations(
      before,
      { sheetId, idFactory: makeId },
      { axis: 'row', kind: 'delete', index: 0, count: 1 },
    );
    expect(command.workbook.comments?.[0].range).toBe('A1:A2');
    expect(command.workbook.worksheets[0].data[1][1]).toBe('=SUM(A1:A2)');
    roundtrip(before, command);

    const peerReply = { id: 'thread', text: 'Keep my reply' };
    const peerEdit = (value: Workbook) =>
      replyToComment(
        writeCells(value, [['peer']], { sheetId: 'other', x: 1, y: 0 }),
        peerReply,
        stamp('reply'),
      );
    const inverse = invertWorkbookOperations(command.operations);
    expect(
      applyWorkbookTransaction(peerEdit(command.workbook), {
        baseline: command.workbook,
        source: 'undo',
        transactionId: 'undo',
        operations: inverse,
      }),
    ).toStrictEqual(peerEdit(before));
  });

  it('uses a semantic line command when accepting a legacy structural suggestion', () => {
    const makeId = idFactory();
    const before = initializeWorkbookIdentities(createWorkbook([['1'], ['=A1']]), makeId);
    const change = { axis: 'row', kind: 'insert', index: 0, count: 1 } satisfies StructureChange;
    const proposal = proposeWorkbookChange(
      before,
      {
        proposed: changeWorkbookStructureWithOperations(
          before,
          { sheetId, idFactory: makeId, materialize: false },
          change,
        ).workbook,
        operation: { sheetId, change },
        summary: 'Insert a row',
      },
      stamp('suggestion'),
    );
    // Earlier structural proposals had a discussion ID but no saved thread.
    delete proposal.comments;
    const withComment = addComment(
      proposal,
      { sheetId, range: 'A2', text: 'Check this' },
      stamp('comment'),
    );
    const decided = decideSuggestionWithOperations(
      withComment,
      { id: 'suggestion', decision: 'accepted', idFactory: makeId },
      stamp('decision'),
    );
    expect(decided.workbook.comments?.[0].range).toBe('A3');
    expect(decided.operations?.[0]).toMatchObject({ kind: 'lines', axis: 'row', action: 'insert' });
    roundtrip(withComment, { workbook: decided.workbook, operations: decided.operations ?? [] });
  });
});

/** A two-by-two workbook with ids from `makeId`. */
const withIds = (makeId: ReturnType<typeof idFactory>) =>
  initializeWorkbookIdentities(
    {
      ...createWorkbook([
        ['1', ''],
        ['', ''],
      ]),
      worksheets: [
        {
          id: sheetId,
          name: 'Sheet1',
          minDimensions: [2, 2],
          data: [
            ['1', ''],
            ['', ''],
          ],
        },
      ],
    },
    makeId,
  );

describe('SE-HOST-5.1: transaction conflicts and bulk structure', () => {
  it('rejects a stale formula with leading whitespace and a deletion of a newly merged line', () => {
    const makeId = idFactory();
    const before = withIds(makeId);
    const inserted = changeWorkbookStructureWithOperations(
      before,
      { sheetId, idFactory: makeId },
      { axis: 'row', kind: 'insert', index: 0, count: 1 },
    ).workbook;
    const stale = writeCellsWithOperations(before, [[' =A1']], { sheetId, x: 1, y: 1 });
    expect(() =>
      applyWorkbookTransaction(inserted, {
        baseline: before,
        source: 'user',
        transactionId: 'formula',
        operations: stale.operations,
      }),
    ).toThrow('structural-cell-baseline');

    const merged = mergeSelection(before, { sheetId, range: { x1: 0, y1: 0, x2: 1, y2: 0 } });
    const deleted = changeWorkbookStructureWithOperations(
      before,
      { sheetId, idFactory: makeId },
      { axis: 'row', kind: 'delete', index: 0, count: 1 },
    );
    expect(() =>
      applyWorkbookTransaction(merged, {
        baseline: before,
        source: 'user',
        transactionId: 'delete',
        operations: deleted.operations,
      }),
    ).toThrow('modified-line');
  });

  it('rejects worksheet deletions that miss newer references and preserves unrelated edits', () => {
    const baseline = createWorkbook([['old', 'old']]);
    baseline.worksheets.push(
      { id: 'data', name: 'Sales Data', data: [['7']] },
      { id: 'notes', name: 'Notes', data: [['3']] },
    );
    const deleted = deleteWorksheet(baseline, 'data');
    const transaction = {
      baseline,
      source: 'user' as const,
      transactionId: 'delete',
      operations: commandOperations(baseline, deleted),
    };
    const newFormula = writeCells(baseline, [["  =SUM('sales data'!A1:A2)"]], {
      sheetId,
      x: 0,
      y: 0,
    });
    const newComment = addComment(
      baseline,
      { sheetId: 'data', range: 'A1', text: 'Keep this note' },
      stamp('thread'),
    );
    const newSuggestion = proposeWorkbookChange(
      baseline,
      { proposed: newFormula, summary: 'Use sales data' },
      stamp('suggestion'),
    );
    for (const latest of [newFormula, newComment, newSuggestion])
      expect(() => applyWorkbookTransaction(latest, transaction)).toThrow(
        'referential-delete-baseline',
      );

    const independent = writeCells(baseline, [['=Notes!A1', '="Sales Data!A1"']], {
      sheetId,
      x: 0,
      y: 0,
    });
    expect(applyWorkbookTransaction(independent, transaction)).toStrictEqual(
      writeCells(deleted, [['=Notes!A1', '="Sales Data!A1"']], { sheetId, x: 0, y: 0 }),
    );
  });

  it('checks a line deletion in the worksheet created by the same transaction', () => {
    const baseline = createWorkbook([['existing']]);
    const added = structuredClone(baseline);
    added.worksheets.push({ id: 'new-sheet', name: 'New', data: [['keep'], ['remove']] });
    const removed = changeWorkbookStructureWithOperations(
      added,
      { sheetId: 'new-sheet', materialize: false, idFactory: idFactory() },
      { axis: 'row', kind: 'delete', index: 1, count: 1 },
    );
    const transaction = {
      baseline,
      transactionId: 'compound',
      source: 'user' as const,
      operations: [...commandOperations(baseline, added), ...removed.operations],
    };
    for (const current of [baseline, structuredClone(baseline)]) {
      expect(applyWorkbookTransaction(current, transaction)).toEqual(removed.workbook);
    }
    expect(() => applyWorkbookTransaction(added, transaction)).toThrow();
  });

  it('checks an updated formatting proposal before deleting its worksheet', () => {
    const initial = createWorkbook([['keep']]);
    initial.worksheets.push({ id: 'data', name: 'Data', data: [['7']] });
    const target = { sheetId: 'data', range: { x1: 0, x2: 0, y1: 0, y2: 0 } };
    const proposeFormat = (base: Workbook, color: string) =>
      proposeWorkbookChange(
        base,
        {
          proposed: formatCells(base, target, { properties: { color } }),
          summary: 'Format',
        },
        stamp('reviewer'),
      );
    const baseline = proposeFormat(initial, 'blue');
    // Earlier clients could persist amendments under the original proposal ID.
    const current = proposeFormat(initial, 'red');
    const deleted = deleteWorksheet(baseline, 'data');
    const transaction = {
      baseline,
      transactionId: 'delete',
      source: 'user' as const,
      operations: commandOperations(baseline, deleted),
    };
    expect(() => applyWorkbookTransaction(current, transaction)).toThrow(
      'referential-delete-baseline',
    );
    expect(applyWorkbookTransaction(baseline, transaction)).toEqual(deleted);
  });

  it('performs a contiguous deletion without cloning the workbook once per line', () => {
    const makeId = idFactory();
    const before = initializeWorkbookIdentities(
      createWorkbook(Array.from({ length: 300 }, () => Array<string>(20).fill(''))),
      makeId,
    );
    before.worksheets[0].minDimensions = [20, 300];
    const deleted = changeWorkbookStructureWithOperations(
      before,
      { sheetId, idFactory: makeId },
      { axis: 'row', kind: 'delete', index: 10, count: 100 },
    );
    const clone = vi.spyOn(globalThis, 'structuredClone');
    try {
      const replay = applyWorkbookTransaction(before, {
        transactionId: 'delete',
        source: 'user',
        baseline: before,
        operations: deleted.operations,
      });
      expect(clone.mock.calls.length).toBeLessThan(10);
      expect(replay).toStrictEqual(deleted.workbook);
    } finally {
      clone.mockRestore();
    }
  });
});

it.each(['row', 'column'] as const)(
  'SE-REVIEW-2.1: accepts a proposed %s at the edge of the implicit viewport with its saved line identities',
  (axis) => {
    const before = createWorkbook([['only']]);
    const makeId = idFactory();
    const change = { axis, kind: 'insert' as const, index: axis === 'row' ? 100 : 26, count: 1 };
    const sheetId = before.worksheets[0].id;
    const proposed = changeWorkbookStructureWithOperations(
      before,
      { sheetId, idFactory: makeId },
      change,
    ).workbook;
    const review = proposeWorkbookChange(
      before,
      { proposed, operation: { sheetId, change }, summary: 'Append' },
      stamp('s'),
    );
    // oxlint-disable-next-line unicorn/prefer-structured-clone -- a JSON round trip, as storage and transport do
    const saved = JSON.parse(JSON.stringify(review));
    const decision = decideSuggestionWithOperations(
      saved,
      { id: 's', decision: 'accepted', idFactory: makeId },
      stamp('accept'),
    );
    expect(decision.workbook.worksheets).toEqual(proposed.worksheets);
    roundtrip(saved, { workbook: decision.workbook, operations: decision.operations ?? [] });
  },
);

it('SE-HOST-5.1: undo restores the last recorded address of an already-outdated suggestion', () => {
  const before = initializeWorkbookIdentities(
    createWorkbook([
      ['left', 'proposed cell'],
      ['below', 'other'],
    ]),
    idFactory(),
  );
  const proposed = writeCellsWithOperations(before, [['new']], { sheetId, x: 1, y: 0 }).workbook;
  const review = proposeWorkbookChange(before, { proposed, summary: 'Edit B1' }, stamp('p'));
  const remove = (base: Workbook, axis: 'row' | 'column', index: number) =>
    changeWorkbookStructureWithOperations(
      base,
      { sheetId, materialize: false },
      { axis, kind: 'delete', index, count: 1 },
    );
  const first = remove(review, 'row', 0);
  expect(first.workbook.suggestions?.[0].outdated).toBe(true);
  const second = remove(first.workbook, 'column', 1);
  roundtrip(review, {
    workbook: second.workbook,
    operations: [...first.operations, ...second.operations],
  });
});

it('SE-HOST-MODEL-2.1: unchanged lowercase formulas create no cell patch and earlier transported patches still replay', () => {
  const before = initializeWorkbookIdentities(createWorkbook([['=a1+b1', 'other']]), idFactory());
  const added = changeWorkbookStructureWithOperations(
    before,
    { sheetId, materialize: false },
    { axis: 'column', kind: 'insert', index: 2, count: 1 },
  );
  expect(added.operations.map((op) => op.kind)).toEqual(['lines']);
  roundtrip(before, added);
  const upper = structuredClone(added.workbook);
  upper.worksheets[0].data[0][0] = '=A1+B1';
  const change = {
    kind: 'cells' as const,
    sheetId,
    changes: [
      {
        address: 'A1',
        beforeAddress: 'A1',
        rowId: before.worksheets[0].rowIds?.[0],
        columnId: before.worksheets[0].columnIds?.[0],
        before: { value: '=a1+b1' },
        after: { value: '=A1+B1' },
      },
    ],
  };
  roundtrip(before, { workbook: upper, operations: [...added.operations, change] });
});

it('SE-HOST-5.1: a line undo consumes its own layout before undoing earlier merge commands', () => {
  const before = initializeWorkbookIdentities(
    createWorkbook([
      [1, 2, 3],
      [4, 5, 6],
    ]),
    idFactory(),
  );
  const merge = (base: Workbook, x2: number) =>
    mergeSelection(base, { sheetId, range: { x1: 0, y1: 0, x2, y2: 1 } });
  const narrow = merge(before, 0),
    wide = merge(narrow, 2);
  const removed = changeWorkbookStructureWithOperations(
    wide,
    { sheetId, materialize: false },
    { axis: 'column', kind: 'delete', index: 0, count: 2 },
  );
  const operations = [
    mergeOperation(before.worksheets[0], narrow.worksheets[0]),
    mergeOperation(narrow.worksheets[0], wide.worksheets[0]),
    ...removed.operations,
  ];
  roundtrip(before, { workbook: removed.workbook, operations });
  const redo = invertWorkbookOperations(invertWorkbookOperations(operations));
  expect(applyWorkbookOperations(before, redo)).toStrictEqual(removed.workbook);
});

it('SE-HOST-5.1: restoring a line frame leaves earlier dimension changes independently invertible', () => {
  const before = initializeWorkbookIdentities(
    createWorkbook([
      [1, 2, 3],
      [4, 5, 6],
    ]),
    idFactory(),
  );
  const narrow = structuredClone(before),
    wide = structuredClone(before);
  narrow.worksheets[0].minDimensions = [1, 2];
  wide.worksheets[0].minDimensions = [3, 2];
  const removed = changeWorkbookStructureWithOperations(
    wide,
    { sheetId, materialize: false },
    { axis: 'column', kind: 'delete', index: 0, count: 2 },
  );
  const operations = [
    geometryOperation(before.worksheets[0], narrow.worksheets[0]),
    geometryOperation(narrow.worksheets[0], wide.worksheets[0]),
    ...removed.operations,
  ];
  roundtrip(before, { workbook: removed.workbook, operations });
});
