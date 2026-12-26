// @vitest-environment jsdom
import { UiProvider } from '@flamboyantengineer/ui-components/core';
import { act, cleanup, render, renderHook, screen } from '@testing-library/react';
import { userEvent } from '@testing-library/user-event';
import { createRef } from 'react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { calculationCellKey, workbookCalculationKey } from '../calculation/publication.js';
import { FULL_CAPABILITIES } from '../host/capabilities.js';
import { createMemoryHost } from '../host/memory-host.js';
import { invertWorkbookOperations } from '../model/operations.js';
import { requireDefined } from '../model/require-defined.js';
import { createWorkbook } from '../model/workbook.js';
import type { SpreadsheetEditorHandle, SpreadsheetEditorProps } from './contracts.js';
import { InsertionActions } from './editor-banners.js';
import { HistoryPanel, PropertiesPanel } from './review-panels.js';
import { SuggestionWorkspace } from './suggestion-discussion.js';
import { useSpreadsheetEditor } from './use-editor.js';

afterEach(cleanup);

function Panels(props: SpreadsheetEditorProps) {
  const editor = useSpreadsheetEditor(props);
  return (
    <UiProvider>
      <HistoryPanel editor={editor} />
      <InsertionActions editor={editor} />
      <PropertiesPanel editor={editor} />
      <output aria-label="Panel feedback">{editor.notice}</output>
    </UiProvider>
  );
}

describe('SE-HOST-1.1: panel commands use accepted host capabilities', () => {
  it('SE-DOC-1.1 enables document insertion only when all source cells of the selected range are ready', async () => {
    const user = userEvent.setup();
    const workbook = createWorkbook([['Anchor', null, 'elsewhere']]);
    workbook.worksheets[0].mergeCells = { A1: [2, 1] };
    const result = calculateWorkbook(workbook);
    result.worksheets[0].values[0][2] = null;
    const key = calculationCellKey('sheet-1', 0, 0);
    const onInsert = vi.fn();
    const editorRef = createRef<SpreadsheetEditorHandle>();
    const snapshot = {
      inputKey: workbookCalculationKey(workbook),
      revision: 1,
      status: 'pending' as const,
      result,
      cellStates: { [key]: 'ready' as const },
    };
    const { rerender } = render(
      <Panels
        value={workbook}
        calculation={{ mode: 'external', snapshot }}
        onInsert={onInsert}
        editorRef={editorRef}
      />,
    );
    act(() => requireDefined(editorRef.current).select({ sheetId: 'sheet-1', range: 'B1' }));
    const button = screen.getByRole('button', { name: 'Insert as document table' });
    expect(button.hasAttribute('disabled')).toBe(false);
    await user.click(button);
    expect(onInsert.mock.calls[0][0].rows[0][0].text).toBe('Anchor');
    const unavailable = structuredClone(result);
    unavailable.worksheets[0].values[0][0] = null;
    unavailable.worksheets[0].values[0][2] = 'elsewhere';
    rerender(
      <Panels
        value={workbook}
        calculation={{
          mode: 'external',
          snapshot: {
            ...snapshot,
            revision: 2,
            status: 'ready',
            result: unavailable,
            cellStates: { [key]: 'unavailable' },
          },
        }}
        onInsert={onInsert}
        editorRef={editorRef}
      />,
    );
    expect(button.hasAttribute('disabled')).toBe(true);
  });

  it('SE-DOC-1.1 leaves other actions available when a table selection exceeds the capture limit', () => {
    const workbook = createWorkbook([['value']]);
    function LargeSelection() {
      const editor = useSpreadsheetEditor({
        value: workbook,
        calculation: {
          mode: 'external',
          snapshot: {
            status: 'ready',
            result: calculateWorkbook(workbook),
            revision: 1,
            inputKey: workbookCalculationKey(workbook),
            cellStates: {},
          },
        },
      });
      return (
        <UiProvider>
          <InsertionActions
            editor={{ ...editor, selection: { x1: 0, y1: 0, x2: 0, y2: 50_000 } }}
          />
        </UiProvider>
      );
    }
    render(<LargeSelection />);
    expect(
      screen.getByRole('button', { name: 'Insert as document table' }).hasAttribute('disabled'),
    ).toBe(true);
    expect(
      screen.getByRole('button', { name: 'Insert as live spreadsheet' }).hasAttribute('disabled'),
    ).toBe(false);
  });

  it('SE-CHROME-1.1 shows properties for tall valid worksheets', () => {
    const rows: string[][] = Array.from({ length: 140_000 }, () => []);
    rows[139_999] = ['last'];
    render(
      <Panels value={createWorkbook(rows)} calculation={{ mode: 'external', snapshot: null }} />,
    );
    expect(screen.getByText('140000')).toBeDefined();
    expect(screen.getByText('Columns').nextElementSibling?.textContent).toBe('1');
  });

  it('SE-ADAPTERS-5.1 returns to local editing history when the host removes history access', () => {
    const host = createMemoryHost();
    const props = { value: createWorkbook(), versions: host.versions, workbookId: 'book' };
    const { rerender } = render(<Panels {...props} />);
    expect(screen.getByRole('heading', { name: 'Version history' })).toBeDefined();
    rerender(<Panels {...props} capabilities={{ ...FULL_CAPABILITIES, history: false }} />);
    expect(screen.getByRole('heading', { name: 'Editing history' })).toBeDefined();
    expect(screen.queryByRole('button', { name: 'Refresh history' })).toBeNull();
  });

  it('ignores delegated history commands the host has disabled', () => {
    const host = { canUndo: false, canRedo: false, undo: vi.fn(), redo: vi.fn() };
    const { result } = renderHook(() => useSpreadsheetEditor({ undo: host }));
    act(() => {
      result.current.undo();
      result.current.redo();
    });
    expect(host.undo).not.toHaveBeenCalled();
    expect(host.redo).not.toHaveBeenCalled();
  });

  it('refreshes an untouched title from the host while retaining a local title draft', async () => {
    const user = userEvent.setup();
    const workbook = { ...createWorkbook(), name: 'Initial title' };
    const { rerender } = render(<Panels value={workbook} />);
    const title = screen.getByRole<HTMLInputElement>('textbox', { name: 'Workbook title' });
    rerender(<Panels value={{ ...workbook, name: 'Remote title' }} />);
    expect(title.value).toBe('Remote title');
    await user.clear(title);
    await user.type(title, 'Local draft');
    rerender(<Panels value={{ ...workbook, name: 'Later remote title' }} />);
    expect(title.value).toBe('Local draft');
  });

  it('retains a title draft and reports a synchronous host rejection without an uncaught UI error', async () => {
    const user = userEvent.setup();
    const onChange = vi.fn(() => {
      throw new Error('Title change rejected');
    });
    render(<Panels defaultValue={createWorkbook()} onChange={onChange} />);
    const title = screen.getByRole<HTMLInputElement>('textbox', { name: 'Workbook title' });
    await user.clear(title);
    await user.type(title, 'Local draft');
    await user.click(screen.getByRole('button', { name: 'Update title' }));
    expect(title.value).toBe('Local draft');
    expect(screen.getByLabelText('Panel feedback').textContent).toBe('Title change rejected');
    expect(onChange).toHaveBeenCalledTimes(1);
  });

  it('introduces appended line identities before writing their cells and removes them on undo', () => {
    const workbook = createWorkbook([['original']]);
    workbook.worksheets[0].rowIds = ['row-original'];
    workbook.worksheets[0].columnIds = ['column-original'];
    const onChange = vi.fn<NonNullable<SpreadsheetEditorProps['onChange']>>();
    const { result } = renderHook(() => useSpreadsheetEditor({ defaultValue: workbook, onChange }));
    act(() => {
      result.current.proposeCells([['new']], 1, 1);
    });
    const [next, context] = onChange.mock.calls[0];
    const rowId = requireDefined(next.worksheets[0].rowIds)[1];
    const columnId = requireDefined(next.worksheets[0].columnIds)[1];
    expect(context.operations).toMatchObject([
      { kind: 'lines', axis: 'row', action: 'insert', index: 1, count: 1, ids: [rowId] },
      { kind: 'lines', axis: 'column', action: 'insert', index: 1, count: 1, ids: [columnId] },
      { kind: 'cells', changes: [{ address: 'B2', rowId, columnId }] },
    ]);
    act(() => {
      result.current.undo();
    });
    expect(onChange.mock.calls[1][1].operations).toMatchObject([
      { kind: 'cells', changes: [{ address: 'B2', after: { value: null } }] },
      { kind: 'lines', axis: 'column', action: 'delete', extentOnly: true, ids: [columnId] },
      { kind: 'lines', axis: 'row', action: 'delete', extentOnly: true, ids: [rowId] },
    ]);
    expect(result.current.workbook).toEqual(workbook);
  });
  it('keeps delegated undo and redo available after a remote value replaces local history', async () => {
    const user = userEvent.setup();
    const undo = vi.fn(),
      redo = vi.fn();
    const props: SpreadsheetEditorProps = {
      value: createWorkbook([['original']]),
      undo: { canUndo: true, canRedo: true, undo, redo },
    };
    const { rerender } = render(<Panels {...props} />);
    await user.click(screen.getByRole('button', { name: 'Undo last change' }));
    expect(undo).toHaveBeenCalledOnce();
    rerender(<Panels {...props} value={createWorkbook([['peer']])} />);
    await user.click(screen.getByRole('button', { name: 'Redo last change' }));
    expect(redo).toHaveBeenCalledOnce();
    rerender(
      <Panels
        {...props}
        undo={{ ...requireDefined(props.undo), canUndo: false, canRedo: false }}
      />,
    );
    expect(screen.getByRole('button', { name: 'Undo last change' }).hasAttribute('disabled')).toBe(
      true,
    );
    expect(screen.getByRole('button', { name: 'Redo last change' }).hasAttribute('disabled')).toBe(
      true,
    );
  });

  it('publishes a workbook-title operation whose inverse removes a previously absent title', async () => {
    const user = userEvent.setup();
    const onChange = vi.fn<NonNullable<SpreadsheetEditorProps['onChange']>>();
    render(<Panels defaultValue={createWorkbook()} onChange={onChange} />);
    const title = screen.getByRole('textbox', { name: 'Workbook title' });
    await user.clear(title);
    await user.type(title, 'Review notes');
    await user.click(screen.getByRole('button', { name: 'Update title' }));
    const [workbook, context] = onChange.mock.calls[0];
    expect(workbook.name).toBe('Review notes');
    expect(context.operations).toEqual([
      { kind: 'workbook-metadata', before: { name: undefined }, after: { name: 'Review notes' } },
    ]);
    expect(invertWorkbookOperations(context.operations)).toEqual([
      { kind: 'workbook-metadata', before: { name: 'Review notes' }, after: { name: undefined } },
    ]);
    await act(async () => {
      await user.click(screen.getByRole('button', { name: 'Undo last change' }));
    });
    expect(onChange.mock.calls[1][0].name).toBeUndefined();
    expect(onChange.mock.calls[1][1].operations).toEqual(
      invertWorkbookOperations(context.operations),
    );
  });
});

function ProposalReview(props: SpreadsheetEditorProps) {
  const editor = useSpreadsheetEditor(props);
  return (
    <UiProvider>
      <button type="button" onClick={() => editor.proposeCells([['different']], 0, 0)}>
        Propose alternative
      </button>
      <SuggestionWorkspace editor={editor} />
    </UiProvider>
  );
}

it.each(['linked', 'legacy'])(
  'SE-REVIEW-2.1, SE-REVIEW-7.1: replies in the original %s proposal discussion',
  async (kind) => {
    const source = createWorkbook([['first']]);
    const identity = createMemoryHost({
      reader: { id: 'original', name: 'Original reviewer' },
    }).identity;
    const { result, unmount } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: source, identity, mode: 'review' }),
    );
    act(() => void result.current.proposeCells([['original proposal']], 0, 0));
    const workbook = structuredClone(result.current.workbook);
    const original = requireDefined(workbook.suggestions)[0];
    if (kind === 'legacy') {
      delete original.commentThreadId;
      delete workbook.comments;
    }
    unmount();
    const second = createMemoryHost({ reader: { id: 'other', name: 'Other reviewer' } }).identity;
    const onChange = vi.fn<NonNullable<SpreadsheetEditorProps['onChange']>>();
    render(
      <ProposalReview
        defaultValue={workbook}
        identity={second}
        mode="review"
        onChange={onChange}
      />,
    );
    const user = userEvent.setup();
    await user.click(screen.getByRole('button', { name: 'Propose alternative' }));
    expect(onChange).not.toHaveBeenCalled();
    expect(screen.getByLabelText('Suggestion discussion').textContent).toContain(
      'original proposal',
    );
    const input = screen.getByRole('textbox', {
      name: kind === 'legacy' ? 'Reply to suggestion' : 'Reply to comment',
    });
    await user.type(input, 'I prefer a different number.');
    await user.click(screen.getByRole('button', { name: 'Post reply' }));
    const [next] = requireDefined(onChange.mock.lastCall);
    const suggestions = requireDefined(next.suggestions);
    const comments = requireDefined(next.comments);
    expect(suggestions).toHaveLength(1);
    expect(suggestions[0]).toMatchObject({ id: original.id, status: 'pending' });
    expect(suggestions[0].changes).toEqual(original.changes);
    expect(comments).toHaveLength(1);
    expect(comments[0].id).toBe(suggestions[0].commentThreadId);
    if (kind === 'linked') expect(comments[0].id).toBe(original.commentThreadId);
    expect(comments[0].entries.at(-1)).toMatchObject({
      author: 'other',
      text: 'I prefer a different number.',
    });
  },
);

function SuggestionPane(props: SpreadsheetEditorProps) {
  const editor = useSpreadsheetEditor(props);
  return (
    <UiProvider>
      <button type="button" onClick={() => editor.proposeCells([['proposed']], 0, 0)}>
        Propose
      </button>
      <button type="button" onClick={() => editor.undo()}>
        Undo
      </button>
      <SuggestionWorkspace editor={editor} />
    </UiProvider>
  );
}

describe('SE-REVIEW-7.2: deleting a suggestion from its menu', () => {
  it('lets the reviewer delete their own suggestion and its discussion, and Undo restores it', async () => {
    const identity = createMemoryHost({ reader: { id: 'reviewer', name: 'Reviewer' } }).identity;
    const onChange = vi.fn<NonNullable<SpreadsheetEditorProps['onChange']>>();
    render(
      <SuggestionPane
        defaultValue={createWorkbook([['first']])}
        identity={identity}
        mode="review"
        onChange={onChange}
      />,
    );
    const user = userEvent.setup();
    await user.click(screen.getByRole('button', { name: 'Propose' }));
    await user.click(screen.getByRole('button', { name: 'More actions' }));
    await user.click(screen.getByRole('menuitem', { name: 'Delete suggestion' }));
    const [deleted, context] = requireDefined(onChange.mock.lastCall);
    expect(deleted.suggestions).toBeUndefined();
    expect(deleted.comments).toBeUndefined();
    expect(context.deletedSuggestion).toBeTruthy();
    expect(screen.queryByRole('article', { name: /^Suggestion:/ })).toBeNull();
    await user.click(screen.getByRole('button', { name: 'Undo' }));
    expect(onChange.mock.lastCall?.[0].suggestions).toHaveLength(1);
    expect(onChange.mock.lastCall?.[0].comments).toHaveLength(1);
  });

  it('offers no delete action to another reviewer', async () => {
    const { result, unmount } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: createWorkbook([['first']]),
        identity: createMemoryHost({ reader: { id: 'reviewer', name: 'Reviewer' } }).identity,
        mode: 'review',
      }),
    );
    act(() => void result.current.proposeCells([['proposed']], 0, 0));
    const workbook = structuredClone(result.current.workbook);
    unmount();
    const other = createMemoryHost({ reader: { id: 'other', name: 'Other' } }).identity;
    render(<SuggestionPane defaultValue={workbook} identity={other} mode="review" />);
    expect(screen.getByRole('article', { name: /^Suggestion:/ })).toBeTruthy();
    expect(screen.queryByRole('button', { name: 'More actions' })).toBeNull();
  });
});
