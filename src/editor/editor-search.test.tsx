// @vitest-environment jsdom
import { act, renderHook, waitFor } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { workbookCalculationKey } from '../calculation/publication.js';
import { createWorkbook } from '../model/workbook.js';
import { useSpreadsheetEditor } from './use-editor.js';

describe('SE-CHROME-1.1, SE-CHROME-3.1 and SE-HOST-4.1: search, clipboard and selection statistics', () => {
  it('starts Previous at the last match and resets the active match for a new query', () => {
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: createWorkbook([['alpha', 'alpha', 'blue', 'alpha']]) }),
    );
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('alpha');
    });
    act(() => result.current.navigateMatch(-1));
    expect(result.current.selection.x1).toBe(3);
    expect(result.current.matchIndex).toBe(2);
    act(() => result.current.setQuery('blue'));
    expect(result.current.matchIndex).toBe(-1);
    act(() => result.current.navigateMatch(1));
    expect(result.current.selection.x1).toBe(2);
  });

  it('does not announce a match as active when committing the previous cell was rejected', () => {
    const onChange = vi.fn(() => {
      throw new Error('Rejected edit');
    });
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: createWorkbook([['before', 'target']]), onChange }),
    );
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('target');
    });
    act(() => result.current.setDraftValue('pending'));
    act(() => expect(() => result.current.navigateMatch(1)).toThrow('Rejected edit'));
    expect(result.current.matchIndex).toBe(-1);
    expect(result.current.selection.x1).toBe(0);
  });

  it('retains a query and searches current worksheets when Find becomes visible again', () => {
    const { result, rerender } = renderHook(
      ({ value, search }) => useSpreadsheetEditor({ value, features: { search } }),
      { initialProps: { value: createWorkbook([['needle', '']]), search: true } },
    );
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('needle');
    });
    expect(result.current.matches).toEqual([{ sheetId: 'sheet-1', x: 0, y: 0, authored: true }]);

    act(() => result.current.setShowFind(false));
    rerender({ value: createWorkbook([['', 'needle']]), search: true });
    expect(result.current.matches).toEqual([]);
    expect(result.current.query).toBe('needle');

    act(() => result.current.setShowFind(true));
    expect(result.current.matches).toEqual([{ sheetId: 'sheet-1', x: 1, y: 0, authored: true }]);
    rerender({ value: createWorkbook([['needle', '']]), search: false });
    expect(result.current.matches).toEqual([]);
    expect(result.current.showFind).toBe(false);
  });

  it('keeps a canonical input and creates no history for a replacement with identical text', () => {
    const workbook = createWorkbook([['1']]);
    const exact = { kind: 'number' as const, numerator: '1', denominator: '3', approximate: false };
    workbook.worksheets[0].inputValues = { A1: exact };
    const onChange = vi.fn();
    const { result } = renderHook(() => useSpreadsheetEditor({ defaultValue: workbook, onChange }));
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('1');
    });
    act(() => expect(result.current.replace(true, '1')).toBe(0));
    expect(result.current.sheet.inputValues?.A1).toEqual(exact);
    expect(result.current.history.past).toHaveLength(0);
    expect(onChange).not.toHaveBeenCalled();

    act(() => expect(result.current.replace(false, '4')).toBe(1));
    expect(result.current.sheet.data[0][0]).toBe('4');
    expect(result.current.sheet.inputValues?.A1).toBeUndefined();
    expect(onChange).toHaveBeenCalledTimes(1);
  });

  it.each([
    { query: 'i', before: ['İ', 'Ii', 'i'], after: ['İ', 'xx', 'x'], hits: [1, 2] },
    { query: 'σ', before: ['ς', 'Σςσ', 'σ'], after: ['x', 'xxx', 'x'], hits: [0, 1, 2] },
  ])(
    'finds and replaces the same Unicode case variants for $query',
    ({ query, before, after, hits }) => {
      const { result } = renderHook(() =>
        useSpreadsheetEditor({ defaultValue: createWorkbook([before]) }),
      );
      act(() => {
        result.current.setShowFind(true);
        result.current.setQuery(query);
      });
      expect(result.current.matches.map((match) => match.x)).toEqual(hits);
      act(() => result.current.navigateMatch(1));
      expect(result.current.selection.x1).toBe(hits[0]);
      act(() => expect(result.current.replace(true, 'x')).toBe(hits.length));
      expect(result.current.sheet.data[0]).toEqual(after);
    },
  );

  it('navigates Unicode matches in shown text and replaces only authored occurrences', () => {
    const workbook = createWorkbook([['ſſ', '=A1']]);
    const snapshot = {
      inputKey: workbookCalculationKey(workbook),
      revision: 1,
      status: 'ready' as const,
      result: calculateWorkbook(workbook),
    };
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: workbook, calculation: { mode: 'external', snapshot } }),
    );
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('s');
    });
    expect(result.current.matches.map((match) => match.authored)).toEqual([true, false]);
    act(() => result.current.navigateMatch(-1));
    expect(result.current.selection.x1).toBe(1);
    act(() => expect(result.current.replace(false, 'x')).toBe(0));
    act(() => result.current.navigateMatch(1));
    act(() => expect(result.current.replace(false, 'x')).toBe(1));
    expect(result.current.sheet.data[0]).toEqual(['xſ', '=A1']);
  });

  it('treats regexp punctuation in the query and dollar substitutions in the replacement literally', () => {
    const workbook = createWorkbook([['a.*b.*', 'aXb', '.*']]);
    const { result } = renderHook(() => useSpreadsheetEditor({ defaultValue: workbook }));
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('.*');
    });
    expect(result.current.matches.map((match) => match.x)).toEqual([0, 2]);
    act(() => expect(result.current.replace(true, '$&')).toBe(2));
    expect(result.current.sheet.data[0]).toEqual(['a$&b$&', 'aXb', '$&']);
  });

  it('keeps a protected draft when it makes the displayed replacement target stale', () => {
    const onChange = vi.fn();
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: createWorkbook([['old value']]), onChange }),
    );
    act(() => {
      result.current.setShowFind(true);
      result.current.setQuery('old');
      result.current.setDraftValue('unsaved draft');
    });
    expect(result.current.matches).toHaveLength(1);
    act(() => expect(result.current.replace(false, 'new')).toBe(0));
    expect(result.current.draftValue).toBe('unsaved draft');
    expect(result.current.draftDirty).toBe(true);
    expect(result.current.sheet.data[0][0]).toBe('old value');
    expect(onChange).not.toHaveBeenCalled();
  });

  it('copies authored inputs instead of blank or stale results while calculation is pending', async () => {
    const workbook = createWorkbook([['label', '=1+2']]);
    const writeText = vi.fn(async () => {});
    const { result } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: workbook,
        calculation: {
          mode: 'external',
          snapshot: { inputKey: workbookCalculationKey(workbook), revision: 1, status: 'pending' },
        },
        clipboard: { readText: async () => '', writeText },
      }),
    );
    act(() => {
      result.current.select({ x1: 0, x2: 1, y1: 0, y2: 0 });
    });
    await act(() => result.current.copy());
    expect(writeText).toHaveBeenCalledExactlyOnceWith('label\t=1+2');
  });

  it('copies current calculated text when results are ready', async () => {
    const workbook = createWorkbook([['label', '=1+2']]);
    const writeText = vi.fn(async () => {});
    const { result } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: workbook,
        calculation: {
          mode: 'external',
          snapshot: {
            inputKey: workbookCalculationKey(workbook),
            revision: 1,
            status: 'ready',
            result: calculateWorkbook(workbook),
          },
        },
        clipboard: { readText: async () => '', writeText },
      }),
    );
    act(() => {
      result.current.select({ x1: 0, x2: 1, y1: 0, y2: 0 });
    });
    await act(() => result.current.copy());
    expect(writeText).toHaveBeenCalledExactlyOnceWith('label\t3');
  });

  it('keeps quantity units in selection summaries and refuses incompatible aggregates', () => {
    const workbook = createWorkbook([['=1 m', '=2 m', '=3 s']]);
    const { result } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: workbook,
        calculation: {
          mode: 'external',
          snapshot: {
            inputKey: workbookCalculationKey(workbook),
            revision: 1,
            status: 'ready',
            result: calculateWorkbook(workbook),
          },
        },
      }),
    );
    act(() => {
      result.current.select({ x1: 0, x2: 1, y1: 0, y2: 0 });
    });
    expect(result.current.summary).toEqual({ count: 2, sum: '3 m', average: '1.5 m' });
    act(() => {
      result.current.select({ x1: 0, x2: 2, y1: 0, y2: 0 });
    });
    expect(result.current.summary).toEqual({ count: 3, sum: '—', average: '—' });
  });
});

it('SE-PERF-2.1 summarizes a large selection intersecting ragged output without counting blank padding', async () => {
  const workbook = createWorkbook([['ignore', '2', '3'], [], ['skip', 'pear']]);
  const { result } = renderHook(() => useSpreadsheetEditor({ defaultValue: workbook }));
  await waitFor(() => expect(result.current.calculation.status).toBe('ready'));
  act(() => result.current.onGridSelection({ x1: 1, x2: 50, y1: 0, y2: 999 }));
  expect(result.current.summary).toEqual({ count: 3, sum: '5', average: '2.5' });
  act(() => result.current.onGridSelection({ x1: 8, x2: 57, y1: 0, y2: 999 }));
  expect(result.current.summary).toEqual({ count: 0, sum: '0', average: '—' });
});

it('SE-CHROME-3.1 finds a reviewer’s visible proposal-only formula and directs Replace to its discussion', () => {
  const workbook = createWorkbook([['base']]);
  const { result } = renderHook(() =>
    useSpreadsheetEditor({ defaultValue: workbook, mode: 'review' }),
  );
  act(() => void result.current.proposeCells([['=LEN("note")']], 1, 2));
  act(() => {
    result.current.setShowFind(true);
    result.current.setQuery('note');
  });
  expect(result.current.matches).toMatchObject([{ authored: true, x: 1, y: 2 }]);
  act(() => expect(result.current.replace(false, 'memo')).toBe(0));
  expect(result.current.previewSheet.data[2][1]).toBe('=LEN("note")');
  expect(result.current.suggestionDiscussion).toBe(result.current.workbook.suggestions?.[0].id);
  expect(result.current.sheet.data).toEqual([['base']]);
  expect(result.current.workbook.suggestions).toHaveLength(1);
});
