// @vitest-environment jsdom
import { act, renderHook } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { FULL_CAPABILITIES } from '../host/capabilities.js';
import { createMemoryHost } from '../host/memory-host.js';
import { createWorkbookSession } from '../host/workbook-session.js';
import { writeCells } from '../model/editing.js';
import { applyWorkbookOperations } from '../model/operation-apply.js';
import { requireDefined } from '../model/require-defined.js';
import { proposeWorkbookChange, replyToSuggestion } from '../model/review.js';
import { annotationOperation } from '../model/structure-operations.js';
import { createWorkbook, type Workbook } from '../model/workbook.js';
import type { SpreadsheetEditorProps } from './contracts.js';
import { useSpreadsheetEditor } from './use-editor.js';

const identity = createMemoryHost({ reader: { id: 'alex', name: 'Alex' } }).identity;

describe('SE-PERF-2.1: undo keeps operations, not workbook copies', () => {
  it('SE-REVIEW-2.1 keeps canonical history out of Reviewing and respects the actor who made each step', () => {
    const workbook = createWorkbook([['before']]);
    const props: SpreadsheetEditorProps = { defaultValue: workbook, identity };
    const { result, rerender } = renderHook<
      ReturnType<typeof useSpreadsheetEditor>,
      SpreadsheetEditorProps
    >((current) => useSpreadsheetEditor(current), { initialProps: props });
    act(() => {
      result.current.proposeCells([['authored']], 0, 0);
    });
    const after = result.current.workbook;
    rerender({ ...props, capabilities: { ...FULL_CAPABILITIES, edit: false } });
    expect(result.current.canUndo).toBe(false);
    act(() => result.current.undo());
    expect(result.current.workbook).toBe(after);
    act(() => {
      result.current.proposeCells([['suggested']], 0, 0);
    });
    const posted = result.current.workbook;
    const pending = requireDefined(posted.suggestions)[0];
    expect(result.current.canUndo).toBe(true);
    act(() => result.current.undo());
    expect(result.current.workbook).toEqual(after);
    act(() => result.current.redo());
    expect(result.current.workbook).toEqual(posted);
    rerender({
      ...props,
      identity: createMemoryHost({ reader: { id: 'other', name: 'Other reader' } }).identity,
    });
    expect(result.current.canUndo).toBe(false);
    rerender(props);
    expect(result.current.canUndo).toBe(true);
    act(() => result.current.decide(pending.id, 'accepted'));
    expect(result.current.canUndo).toBe(true);
    act(() => result.current.undo());
    expect(result.current.workbook.suggestions?.[0]).toMatchObject({
      id: pending.id,
      status: 'pending',
      withdrawalLocked: true,
    });
    const reopened = result.current.workbook;
    expect(result.current.canUndo).toBe(false);
    act(() => result.current.undo());
    expect(result.current.workbook).toBe(reopened);
    expect(result.current.canRedo).toBe(true);
    act(() => result.current.redo());
    expect(result.current.sheet.data[0][0]).toBe('suggested');
  });

  it('undoes and redoes every kind of step back to exactly the same workbook', () => {
    const { result } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: createWorkbook([
          ['1', '=A1*2'],
          ['3', 'text'],
        ]),
        identity,
      }),
    );
    const e = () => result.current;
    const select =
      (x1: number, y1: number, x2 = x1, y2 = y1) =>
      () =>
        void e().select({ x1, y1, x2, y2 });
    // Each step is a list of actions, each acted on its own render.
    const steps: [string, ...(() => void)[]][] = [
      [
        'edit beyond the extent',
        select(3, 4),
        () => e().setDraftValue('far'),
        () => e().applyFormula(),
      ],
      ['format', select(0, 0, 1, 1), () => e().format({ 'font-weight': 'bold' })],
      ['border', () => e().border('outside')],
      ['merge', () => e().merge()],
      ['unmerge', () => e().merge(true)],
      ['comment', () => e().beginComment(), () => e().postComment('Check this')],
      ['paste', () => e().pasteCells([['7', '8']], 0, 2)],
      ['clear', select(0, 1), () => e().clear()],
      ['rename', () => e().renameSheet('sheet-1', 'Data')],
      ['add sheet', () => e().sheetCommand('add')],
      ['reorder', () => e().sheetCommand('right', 'sheet-1')],
      ['insert row', select(0, 0), () => e().structure('row', 'insert')],
      [
        'replace',
        () => {
          e().setShowFind(true);
          e().setQuery('text');
        },
        () => e().replace(true, 'words'),
      ],
    ];
    const states: Workbook[] = [e().workbook];
    for (const [, ...actions] of steps) {
      for (const action of actions) act(() => void action());
      states.push(e().workbook);
    }
    expect(e().history.past).toHaveLength(steps.length);
    for (let index = steps.length - 1; index >= 0; index--) {
      act(() => e().undo());
      expect(e().workbook, `undo ${steps[index][0]}`).toStrictEqual(states[index]);
    }
    for (let index = 1; index <= steps.length; index++) {
      act(() => e().redo());
      expect(e().workbook, `redo ${steps[index - 1][0]}`).toStrictEqual(states[index]);
    }
    const kept = e().history.past.map((entry) => 'snapshot' in entry);
    expect(kept).toEqual(steps.map(([name]) => ['add sheet', 'insert row'].includes(name)));
  });
});

it('SE-REVIEW-7.1 lets a comment-only reader undo and redo a comment beyond the authored extent', () => {
  const workbook = createWorkbook([['original']]);
  const { result } = renderHook(() =>
    useSpreadsheetEditor({
      defaultValue: workbook,
      identity,
      capabilities: { ...FULL_CAPABILITIES, edit: false, suggest: false },
    }),
  );
  act(() => {
    result.current.select({ x1: 4, y1: 2, x2: 4, y2: 2 });
  });
  act(() => {
    result.current.beginComment();
    result.current.postComment('Check E3');
  });
  const posted = result.current.workbook;
  expect(posted.comments?.[0].range).toBe('E3');
  expect(result.current.canWrite).toBe(false);
  expect(result.current.canUndo).toBe(true);
  act(() => result.current.undo());
  expect(result.current.workbook).toStrictEqual(workbook);
  expect(result.current.canRedo).toBe(true);
  act(() => result.current.redo());
  expect(result.current.workbook).toStrictEqual(posted);
});

it('SE-REVIEW-2.1 preserves a remote reply and competing proposal across local Undo and Redo', () => {
  const props = {
    value: createWorkbook([['10']]),
    mode: 'review' as const,
    identity,
    onChange: vi.fn<NonNullable<SpreadsheetEditorProps['onChange']>>(),
  };
  const { result, rerender } = renderHook<
    ReturnType<typeof useSpreadsheetEditor>,
    SpreadsheetEditorProps
  >((current) => useSpreadsheetEditor(current), { initialProps: props });
  act(() => void result.current.proposeCells([['12']], 0, 0));
  const proposed = requireDefined(props.onChange.mock.lastCall)[0];
  rerender({ ...props, value: proposed });
  const peer = { id: 'other', name: 'Other reviewer' };
  const proposal = requireDefined(proposed.suggestions)[0];
  const replied = replyToSuggestion(
    proposed,
    { id: proposal.id, text: 'Please discuss' },
    {
      id: 'other-reply',
      actor: peer,
      time: '2026-01-02T00:00:00Z',
    },
  );
  rerender({ ...props, value: replied });
  expect(result.current.canUndo).toBe(false);
  act(() => result.current.undo());
  expect(result.current.workbook.comments?.[0].entries.at(-1)?.text).toBe('Please discuss');
  // Undoing an author decision makes it available to redo until the host changes the baseline.
  const author = { ...props, mode: 'author' as const };
  rerender({ ...author, value: replied });
  act(() => result.current.decide(proposal.id, 'accepted'));
  rerender({ ...author, value: requireDefined(props.onChange.mock.lastCall)[0] });
  act(() => result.current.undo());
  const undone = requireDefined(props.onChange.mock.lastCall)[0];
  rerender({ ...author, value: undone });
  expect(result.current.canRedo).toBe(true);
  const external = proposeWorkbookChange(
    undone,
    {
      proposed: writeCells(undone, [['other']], { sheetId: 'sheet-1', x: 1, y: 0 }),
      summary: 'Peer proposal',
    },
    { id: 'peer-proposal', actor: peer, time: '2026-01-02T00:00:00Z' },
  );
  rerender({ ...props, value: external });
  expect(result.current.canRedo).toBe(false);
  act(() => result.current.redo());
  expect(result.current.workbook.suggestions).toEqual(external.suggestions);
});

it('SE-REVIEW-2.1 rejects a stale delegated Undo before React rerenders and permits the posting reviewer afterward', () => {
  const workbook = createWorkbook([['value']]);
  const undo = { canUndo: true, canRedo: false, undo: vi.fn(), redo: vi.fn() };
  const { result } = renderHook(() =>
    useSpreadsheetEditor({ defaultValue: workbook, mode: 'review', identity, undo }),
  );
  const old = result.current.undo;
  act(() => {
    result.current.proposeCells([['proposed']], 0, 0);
    old();
  });
  expect(undo.undo).not.toHaveBeenCalled();
  expect(result.current.canUndo).toBe(true);
  act(() => result.current.undo());
  expect(undo.undo).toHaveBeenCalledOnce();
  expect(result.current.workbook.suggestions?.[0].status).toBe('pending');
});

it('SE-REVIEW-2.1 rechecks the canonical discussion and reader before delegating Undo of a rebased proposal', async () => {
  const workbook = createWorkbook([['base']]);
  const host = createMemoryHost({ workbooks: { book: workbook } });
  const session = createWorkbookSession({
    workbooks: host.workbooks,
    workbookId: 'book',
    autosaveDelay: Infinity,
  });
  await session.ready;
  const props = {
    value: workbook,
    session,
    mode: 'review' as const,
    identity,
    acceptChange: vi.fn((next: Workbook) => ({ ...next, name: 'Rebased' })),
    undo: { canUndo: true, canRedo: false, undo: vi.fn(), redo: vi.fn() },
  };
  const { result, rerender } = renderHook<
    ReturnType<typeof useSpreadsheetEditor>,
    SpreadsheetEditorProps
  >((current) => useSpreadsheetEditor(current), { initialProps: props });
  act(() => void result.current.proposeCells([['new']], 0, 0));
  const accepted = requireDefined(props.acceptChange.mock.results.at(-1)).value;
  rerender({ ...props, value: accepted });
  expect(result.current.canUndo).toBe(true);
  const stale = result.current.undo;
  const proposal = requireDefined(accepted.suggestions)[0];
  const peer = { id: 'other', name: 'Other reader' };
  const other = createMemoryHost({ reader: peer }).identity;
  rerender({ ...props, value: accepted, identity: other });
  expect(result.current.canUndo).toBe(false);
  act(() => result.current.undo());
  const replied = replyToSuggestion(
    accepted,
    { id: proposal.id, text: 'Please review' },
    {
      id: 'peer-reply',
      actor: peer,
      time: '2026-01-02T00:00:00Z',
    },
  );
  rerender({ ...props, value: replied });
  expect(result.current.canUndo).toBe(false);
  act(() => {
    stale();
    result.current.undo();
  });
  expect(props.undo.undo).not.toHaveBeenCalled();
  session.close();
});

it('SE-REVIEW-2.1 undoes only the reply above a pending cell proposal and retains structure undo', () => {
  const base = createWorkbook([['value']]);
  const { result } = renderHook(() =>
    useSpreadsheetEditor({ defaultValue: base, mode: 'review', identity }),
  );
  act(() => void result.current.proposeCells([['proposed']], 0, 0));
  const posted = result.current.workbook;
  const id = requireDefined(posted.suggestions)[0].id;
  act(() =>
    result.current.commit(
      replyToSuggestion(posted, { id, text: 'A reply' }, result.current.stamp()),
      'Reply to suggestion',
      { historyPermission: 'comment' },
    ),
  );
  expect(result.current.canUndo).toBe(true);
  act(() => result.current.undo());
  expect(result.current.workbook).toEqual(posted);
  expect(result.current.canUndo).toBe(true);
  const layout = structuredClone(result.current.workbook);
  layout.worksheets[0].minDimensions = [2, 2];
  act(() => void result.current.mutate(layout, 'Propose layout'));
  expect(result.current.workbook.suggestions?.at(-1)?.structure).toBeTruthy();
  expect(result.current.canUndo).toBe(true);
  act(() => result.current.undo());
  expect(result.current.workbook).toEqual(posted);
  expect(result.current.canUndo).toBe(true);
  act(() => result.current.undo());
  expect(result.current.workbook).toEqual(base);
});

it('SE-REVIEW-2.1 keeps withdrawal locked after the other reviewer undoes their reply', () => {
  const props = {
    defaultValue: createWorkbook([['original']]),
    mode: 'review' as const,
    identity,
    onChange: vi.fn<NonNullable<SpreadsheetEditorProps['onChange']>>(),
  };
  const { result, rerender } = renderHook<
    ReturnType<typeof useSpreadsheetEditor>,
    SpreadsheetEditorProps
  >((current) => useSpreadsheetEditor(current), { initialProps: props });
  act(() => void result.current.proposeCells([['suggested']], 0, 0));
  const id = requireDefined(result.current.workbook.suggestions)[0].id;
  expect(result.current.canUndo).toBe(true);
  rerender({
    ...props,
    identity: createMemoryHost({ reader: { id: 'peer', name: 'Peer' } }).identity,
  });
  expect(result.current.canUndo).toBe(false);
  act(() =>
    result.current.commit(
      replyToSuggestion(
        result.current.workbook,
        { id, text: 'Peer reply' },
        result.current.stamp(),
      ),
      'Reply',
      { historyPermission: 'comment' },
    ),
  );
  const replied = result.current.workbook;
  expect(result.current.canUndo).toBe(true);
  act(() => result.current.undo());
  const reopened = result.current.workbook;
  expect(reopened.comments?.[0].entries.some((post) => post.author === 'peer')).toBe(false);
  expect(reopened.suggestions?.[0]).toMatchObject({
    id,
    status: 'pending',
    withdrawalLocked: true,
  });
  const context = requireDefined(props.onChange.mock.lastCall)[1];
  expect(applyWorkbookOperations(replied, context.operations)).toEqual(reopened);
  rerender(props);
  expect(result.current.canUndo).toBe(false);
  act(() => result.current.undo());
  expect(result.current.workbook).toBe(reopened);
});

it('SE-REVIEW-2.1 checks the session workbook if a reply arrives before a delegated Undo rerenders', async () => {
  const host = createMemoryHost({ workbooks: { book: createWorkbook([['base']]) } });
  const session = createWorkbookSession({
    workbooks: host.workbooks,
    workbookId: 'book',
    autosaveDelay: Infinity,
  });
  await session.ready;
  const undo = { canUndo: true, canRedo: false, undo: vi.fn(), redo: vi.fn() };
  const { result } = renderHook(() =>
    useSpreadsheetEditor({ session, mode: 'review', identity, undo }),
  );
  act(() => void result.current.proposeCells([['proposed']], 0, 0));
  const posted = result.current.workbook;
  const id = requireDefined(posted.suggestions)[0].id;
  const stale = result.current.undo;
  const reply = replyToSuggestion(
    posted,
    { id, text: 'Different reviewer' },
    {
      id: 'peer-reply',
      actor: { id: 'peer', name: 'Peer' },
      time: '2026-01-02T00:00:00Z',
    },
  );
  act(() => {
    session.change(reply, {
      transactionId: 'peer',
      source: 'user',
      baseline: posted,
      operations: [annotationOperation(posted, reply)],
    });
    stale();
  });
  expect(undo.undo).not.toHaveBeenCalled();
  expect(result.current.canUndo).toBe(false);
  session.close();
});
