// @vitest-environment jsdom
import { act, renderHook, waitFor } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import { createMemoryHost } from '../host/memory-host.js';
import { createMemoryPresenceRoom } from '../host/memory-presence.js';
import { createWorkbook } from '../model/workbook.js';
import type { SpreadsheetClipboardData } from './clipboard-payload.js';
import { useSpreadsheetEditor } from './use-editor.js';

const at = (x: number) => ({ x1: x, x2: x, y1: 0, y2: 0 });

function richClipboard() {
  let data: SpreadsheetClipboardData = { text: '' };
  return {
    readText: async () => data.text,
    writeText: async (text: string) => {
      data = { text };
    },
    rich: {
      read: async () => data,
      write: async (next: SpreadsheetClipboardData) => {
        data = next;
      },
    },
  };
}

function heldRead() {
  let resolve = (_text: string) => {};
  const promise = new Promise<string>((finish) => {
    resolve = finish;
  });
  return { promise, resolve };
}

describe('SE-CHROME-3.1: native and host clipboard actions preserve ownership', () => {
  it('moves a verified cut exactly once and preserves a source when external text matches it', async () => {
    const clipboard = richClipboard();
    const onChange = vi.fn();
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: createWorkbook([['=1+1']]), clipboard, onChange }),
    );
    await waitFor(() => expect(result.current.calculation.pending).toBe(false));
    await act(() => result.current.copy(true));
    expect(await clipboard.readText()).toBe('2');
    await clipboard.writeText('2');
    act(() => void result.current.select(at(1)));
    await act(() => result.current.paste());
    expect(result.current.sheet.data[0]).toEqual(['=1+1', '2']);

    act(() => void result.current.select(at(0)));
    await act(() => result.current.copy(true));
    act(() => void result.current.select(at(2)));
    await act(() => result.current.paste());
    expect(result.current.sheet.data[0]).toEqual([null, '2', '=1+1']);
    act(() => void result.current.select(at(3)));
    await act(() => result.current.paste());
    expect(result.current.sheet.data[0]).toEqual([null, '2', '=1+1', '2']);
    expect(onChange).toHaveBeenCalledTimes(3);
  });

  it.each(['formula bar', 'grid'])(
    'preserves a newer %s draft at the destination of a delayed paste',
    async (location) => {
      const held = heldRead();
      const onChange = vi.fn();
      const { result } = renderHook(() =>
        useSpreadsheetEditor({
          defaultValue: createWorkbook([['old']]),
          onChange,
          clipboard: { readText: () => held.promise, writeText: async () => {} },
        }),
      );
      const pending = result.current.paste();
      act(() => {
        if (location === 'grid') result.current.setNativeDraft({ x: 0, y: 0, text: 'new draft' });
        else result.current.setDraftValue('new draft');
      });
      await act(async () => {
        held.resolve('clipboard');
        await pending;
      });
      expect(result.current.sheet.data).toEqual([['old']]);
      expect(result.current.draftCell?.text).toBe('new draft');
      expect(onChange).not.toHaveBeenCalled();
    },
  );

  it('publishes a delayed paste through the current host callback', async () => {
    const held = heldRead();
    const original = vi.fn(),
      current = vi.fn();
    const value = createWorkbook([['old']]);
    const clipboard = { readText: () => held.promise, writeText: async () => {} };
    const { result, rerender } = renderHook(
      (onChange) => useSpreadsheetEditor({ value, onChange, clipboard }),
      { initialProps: original },
    );
    const paste = result.current.paste();
    rerender(current);
    await act(async () => {
      held.resolve('new');
      await paste;
    });
    expect(original).not.toHaveBeenCalled();
    expect(current).toHaveBeenCalledOnce();
    expect(current.mock.calls[0][0].worksheets[0].data).toEqual([['new']]);
  });

  it('discards a pending paste when the active reader changes', async () => {
    const held = heldRead();
    const value = createWorkbook([['old']]);
    const onChange = vi.fn();
    const clipboard = { readText: () => held.promise, writeText: async () => {} };
    const first = createMemoryHost({ reader: { id: 'one', name: 'First' } }).identity;
    const second = createMemoryHost({ reader: { id: 'two', name: 'Second' } }).identity;
    const { result, rerender } = renderHook(
      (identity) => useSpreadsheetEditor({ value, clipboard, onChange, identity }),
      { initialProps: first },
    );
    const pending = result.current.paste();
    rerender(second);
    await act(async () => {
      held.resolve('clipboard');
      await pending;
    });
    expect(onChange).not.toHaveBeenCalled();
    expect(result.current.sheet.data).toEqual([['old']]);
  });

  it('does not commit a delayed paste after the reader leaves Authoring', async () => {
    const held = heldRead();
    const onChange = vi.fn();
    const { result } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: createWorkbook([['old']]),
        clipboard: { readText: () => held.promise, writeText: async () => {} },
        onChange,
      }),
    );
    const paste = result.current.paste();
    act(() => result.current.setMode('read'));
    await act(async () => {
      held.resolve('new');
      await paste;
    });
    expect(result.current.sheet.data).toEqual([['old']]);
    expect(onChange).not.toHaveBeenCalled();
  });

  it('checks edit locks that arrive while the clipboard is being read', async () => {
    const held = heldRead();
    const onChange = vi.fn();
    const room = createMemoryPresenceRoom();
    const presence = room.join({ id: 'local', name: 'Local' });
    const peer = room.join({ id: 'remote', name: 'Remote' });
    const { result } = renderHook(() =>
      useSpreadsheetEditor({
        defaultValue: createWorkbook([['old']]),
        workbookId: 'book',
        presence,
        clipboard: { readText: () => held.promise, writeText: async () => {} },
        onChange,
      }),
    );
    const paste = result.current.paste();
    const place = { sheetId: 'sheet-1', range: 'A1' };
    act(() => peer.publish('book', { at: place, editLock: place, status: 'active' }));
    await act(async () => {
      held.resolve('new');
      await paste;
    });
    expect(onChange).not.toHaveBeenCalled();
    expect(result.current.notice).toContain('Remote is editing a cell');
  });
});

it('SE-CHROME-3.1 downgrades a delayed cut when a newer native edit starts at its source', async () => {
  const clipboard = richClipboard();
  const held = heldRead();
  const write = clipboard.rich.write;
  clipboard.rich.write = async (data) => {
    await held.promise;
    await write(data);
  };
  const workbook = createWorkbook([['source']]);
  const { result } = renderHook(() => useSpreadsheetEditor({ defaultValue: workbook, clipboard }));
  const cutting = result.current.copy(true);
  act(() => result.current.setNativeDraft({ x: 0, y: 0, text: 'still editing' }));
  await act(async () => {
    held.resolve('');
    await cutting;
  });
  expect(result.current.notice).toContain('Nothing was cut');
  act(() => result.current.setNativeDraft(null));
  act(() => void result.current.select(at(1)));
  await act(() => result.current.paste());
  expect(result.current.sheet.data[0]).toEqual(['source', 'source']);
});

it('SE-CHROME-3.1 copies the visible native draft as text and preserves its formula in a rich paste', async () => {
  const clipboard = richClipboard();
  const workbook = createWorkbook([['old']]);
  const { result } = renderHook(() => useSpreadsheetEditor({ defaultValue: workbook, clipboard }));
  act(() => result.current.setNativeDraft({ x: 0, y: 0, text: '=A2' }));
  await act(() => result.current.copy());
  expect(await clipboard.readText()).toBe('=A2');
  act(() => result.current.setNativeDraft(null));
  act(() => void result.current.select(at(1)));
  await act(() => result.current.paste());
  expect(result.current.sheet.data[0]).toEqual(['old', '=B2']);
});

it.each(['formula bar', 'grid'])(
  'SE-CHROME-3.1 protects a newer %s edit inside a delayed multi-cell paste',
  async (location) => {
    const held = heldRead();
    const workbook = createWorkbook([['A', 'B']]);
    const clipboard = { readText: () => held.promise, writeText: async () => {} };
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ defaultValue: workbook, clipboard }),
    );
    const pasting = result.current.paste();
    act(() => void result.current.select(at(1)));
    act(() => {
      if (location === 'grid') result.current.setNativeDraft({ x: 1, y: 0, text: 'typing' });
      else result.current.setDraftValue('typing');
    });
    await act(async () => {
      held.resolve('older A\tolder B');
      await pasting;
    });
    expect(result.current.sheet.data[0]).toEqual(['A', 'B']);
    expect(result.current.draftCell?.text).toBe('typing');
    expect(result.current.notice).toContain('destination');
  },
);

it('SE-REVIEW-2.1 directs a rich paste that matches canonical values to its existing discussion', async () => {
  const clipboard = richClipboard();
  const workbook = createWorkbook([['base', 'base', 'base']]);
  const { result } = renderHook(() =>
    useSpreadsheetEditor({ defaultValue: workbook, mode: 'review', clipboard }),
  );
  act(() => void result.current.proposeCells([['proposed']], 2, 0));
  await act(() => result.current.copy());
  act(() => void result.current.select({ x1: 1, x2: 2, y1: 0, y2: 0 }));
  await act(() => result.current.paste());
  expect(result.current.suggestionDiscussion).toBe(result.current.workbook.suggestions?.[0].id);
  expect(result.current.workbook.suggestions).toHaveLength(1);
  expect(result.current.previewSheet.data[0]).toEqual(['base', 'base', 'proposed']);
});
