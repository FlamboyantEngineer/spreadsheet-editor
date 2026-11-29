// @vitest-environment jsdom
import { act, renderHook } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { FULL_CAPABILITIES } from '../host/capabilities.js';
import { createMemoryHost } from '../host/memory-host.js';
import { writeCells } from '../model/editing.js';
import { requireDefined } from '../model/require-defined.js';
import { proposeWorkbookChange, replyToSuggestion } from '../model/review.js';
import { createWorkbook, type Workbook } from '../model/workbook.js';
import type { SpreadsheetEditorProps } from './contracts.js';
import { useSpreadsheetEditor } from './use-editor.js';

const identity = createMemoryHost({ reader: { id: 'alex', name: 'Alex' } }).identity;

describe('SE-9: undo keeps operations, not workbook copies', () => {
  it('SE-REVIEW-2.1 keeps canonical history out of Reviewing and respects the actor who made each step', () => {
    const workbook = createWorkbook([['before']]);
    const props: SpreadsheetEditorProps = { defaultValue: workbook, identity };
    const { result, rerender } = renderHook(
      (current: SpreadsheetEditorProps) => useSpreadsheetEditor(current),
      { initialProps: props },
    );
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
    expect(result.current.canUndo).toBe(true);
    act(() => result.current.undo());
    expect(result.current.workbook).toEqual(after);
    expect(result.current.canUndo).toBe(false);
    rerender({
      ...props,
      identity: createMemoryHost({ reader: { id: 'other', name: 'Other reader' } }).identity,
    });
    expect(result.current.canRedo).toBe(false);
    act(() => result.current.redo());
    expect(result.current.workbook).toEqual(after);
    rerender(props);
    expect(result.current.canUndo).toBe(true);
    act(() => result.current.undo());
    expect(result.current.sheet.data).toEqual([['before']]);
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
    const steps: [string, ...(() => unknown)[]][] = [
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
  const { result, rerender } = renderHook(
    (current: SpreadsheetEditorProps) => useSpreadsheetEditor(current),
    { initialProps: props as SpreadsheetEditorProps },
  );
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
  // A fresh local creation can be undone until someone else changes its baseline.
  act(() => void result.current.proposeCells([['20']], 1, 0));
  rerender({ ...props, value: requireDefined(props.onChange.mock.lastCall)[0] });
  act(() => result.current.undo());
  const undone = requireDefined(props.onChange.mock.lastCall)[0];
  rerender({ ...props, value: undone });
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
