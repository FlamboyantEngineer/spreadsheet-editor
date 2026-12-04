// @vitest-environment jsdom
import { act, render, renderHook, waitFor } from '@testing-library/react';
import { createRef, useLayoutEffect } from 'react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type {
  HostResult,
  SavedState,
  VersionStoreAdapter,
  WorkbookStoreAdapter,
  WorkbookVersion,
} from '../host/adapters.js';
import { FULL_CAPABILITIES } from '../host/capabilities.js';
import { createMemoryHost } from '../host/memory-host.js';
import { createWorkbookSession } from '../host/workbook-session.js';
import { requireDefined } from '../model/require-defined.js';
import { createWorkbook } from '../model/workbook.js';
import type { SpreadsheetEditorHandle } from './contracts.js';
import { SpreadsheetEditor } from './spreadsheet-editor.js';
import { useSpreadsheetEditor } from './use-editor.js';
import { useWorkbookSession } from './use-workbook-session.js';

// Every editor here renders the real grid in jsdom: about 2 s per render alone, several times
// that on a busy CI runner, so the default 5 s budget is too tight for tests that render twice.
vi.setConfig({ testTimeout: 30_000 });

// The real grid renders in jsdom, which has no ResizeObserver; layout is covered in Chromium.
beforeEach(() => {
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      unobserve() {}
      disconnect() {}
    },
  );
});
afterEach(() => {
  vi.unstubAllGlobals();
});

const version: WorkbookVersion = {
  revision: 'r0',
  sequence: 0,
  savedAt: '2026-01-01T00:00:00Z',
  author: 'alex',
  label: 'Saved',
};
/** A version store holding `version`, whose content is a one-cell workbook. */
function versionStore() {
  return {
    list: vi.fn<VersionStoreAdapter['list']>(async () => ({ ok: true, value: [version] })),
    load: vi.fn<VersionStoreAdapter['load']>(async () => ({
      ok: true,
      value: createWorkbook([['old']]),
    })),
  };
}

/** A loaded session whose saves wait until the test answers them through `answers`. */
async function heldSession(data: string[][]) {
  const inner = createMemoryHost({ workbooks: { book: createWorkbook(data) } }).workbooks;
  const answers: ((result?: HostResult<SavedState>) => void)[] = [];
  const save = vi.fn<WorkbookStoreAdapter['save']>(
    (id, request) =>
      new Promise((resolve) => {
        answers.push((result) =>
          result ? resolve(result) : void inner.save(id, request).then(resolve),
        );
      }),
  );
  const session = createWorkbookSession({
    workbooks: { load: inner.load, save },
    workbookId: 'book',
    autosaveDelay: Infinity,
  });
  await session.ready;
  return { session, save, answers };
}

describe('SE-HOST-2.1 and SE-SESSION-1.4: session replacement', () => {
  it('invalidates the previous handle and drops its draft when a loaded session replaces it', async () => {
    const first = await heldSession([['first']]);
    const second = await heldSession([['second']]);
    const editorRef = createRef<SpreadsheetEditorHandle>();
    const { rerender, unmount } = render(
      <SpreadsheetEditor chrome="minimal" session={first.session} editorRef={editorRef} />,
    );
    const previous = requireDefined(editorRef.current);
    await act(async () => {
      previous.restoreDraft({ sheetId: 'sheet-1', x: 0, y: 0, text: 'first draft' });
    });
    expect(previous.getState().draftDirty).toBe(true);
    rerender(<SpreadsheetEditor chrome="minimal" session={second.session} editorRef={editorRef} />);
    const current = requireDefined(editorRef.current);
    expect(() => previous.getSnapshot()).toThrow('The editor session has ended.');
    expect(current.getSnapshot().worksheets[0].data).toEqual([['second']]);
    expect(current.getState().draftDirty).toBe(false);
    unmount();
    first.session.close();
    second.session.close();
  });

  it('reschedules pending saves and recovery without replacing the active editor', async () => {
    vi.useFakeTimers();
    const baseline = createWorkbook([['before']]);
    const host = createMemoryHost({ workbooks: { book: baseline } });
    const save = vi.spyOn(host.workbooks, 'save');
    const put = vi.spyOn(host.drafts, 'put');
    const editorRef = createRef<SpreadsheetEditorHandle>();
    const { result, rerender, unmount } = renderHook(
      ({ autosaveDelay, draftDelay }) => {
        const session = useWorkbookSession({
          workbooks: host.workbooks,
          workbookId: 'book',
          drafts: host.drafts,
          autosaveDelay,
          draftDelay,
        });
        return { session, editor: useSpreadsheetEditor({ session, editorRef }) };
      },
      { initialProps: { autosaveDelay: Infinity, draftDelay: 300 } },
    );
    try {
      await act(async () => {
        await result.current.session?.ready;
      });
      const first = requireDefined(result.current.session);
      const handle = requireDefined(editorRef.current);
      act(() => {
        result.current.editor.setDraftValue('changed');
        handle.commitDraft();
        result.current.editor.setDraftValue('still typing');
      });
      await act(async () => {
        await vi.advanceTimersByTimeAsync(20);
      });
      rerender({ autosaveDelay: 70, draftDelay: 30 });
      expect(result.current.session).toBe(first);
      expect(editorRef.current).toBe(handle);
      expect(handle.getSnapshot().worksheets[0].data).toEqual([['changed']]);
      expect(handle.getState().draftDirty).toBe(true);
      await act(async () => {
        await vi.advanceTimersByTimeAsync(29);
      });
      expect(put).not.toHaveBeenCalled();
      await act(async () => {
        await vi.advanceTimersByTimeAsync(1);
      });
      expect(put.mock.calls[0]?.[1].content.worksheets[0].data).toEqual([['changed']]);
      // Changing the scheduled save leaves the finished recovery write idle.
      rerender({ autosaveDelay: Infinity, draftDelay: 10 });
      await act(async () => {
        await vi.advanceTimersByTimeAsync(100);
      });
      expect(save).not.toHaveBeenCalled();
      expect(put).toHaveBeenCalledTimes(1);
      rerender({ autosaveDelay: 40, draftDelay: 10 });
      await act(async () => {
        await vi.advanceTimersByTimeAsync(40);
      });
      expect(save.mock.calls[0]?.[1].content.worksheets[0].data).toEqual([['changed']]);
      expect(first.status().dirty).toBe(false);
      expect(handle.getState().draftDirty).toBe(true);
    } finally {
      unmount();
      vi.useRealTimers();
    }
  });

  it('returns a session only for the current hook configuration', async () => {
    const { workbooks } = createMemoryHost({
      workbooks: { first: createWorkbook([['first']]), second: createWorkbook([['second']]) },
    });
    const observed: string[] = [];
    const { result, rerender } = renderHook(
      (workbookId: string) => {
        const session = useWorkbookSession({ workbooks, workbookId, autosaveDelay: Infinity });
        useLayoutEffect(() => {
          if (session) observed.push(`${workbookId}:${session.workbookId}`);
        }, [session, workbookId]);
        return session;
      },
      { initialProps: 'first' },
    );
    expect(result.current?.workbookId).toBe('first');
    rerender('second');
    expect(result.current?.workbookId).toBe('second');
    expect(observed).toEqual(['first:first', 'second:second']);
    await result.current?.ready;
  });
});

describe('SE-HOST-2.1 and SE-SESSION-1.4: flushes cover each requested edit', () => {
  it('commits a newer draft and waits for a newer save when another flush is pending', async () => {
    const editorRef = createRef<SpreadsheetEditorHandle>();
    const { session, save, answers } = await heldSession([['before']]);
    const { result } = renderHook(() => useSpreadsheetEditor({ session, editorRef }));
    act(() => {
      result.current.setDraftValue('first');
    });
    let first!: Promise<void>;
    act(() => {
      first = requireDefined(editorRef.current).flush();
    });
    await waitFor(() => expect(save).toHaveBeenCalledTimes(1));
    act(() => {
      result.current.setDraftValue('second');
    });
    let second!: Promise<void>;
    let secondSettled = false;
    act(() => {
      second = requireDefined(editorRef.current)
        .flush()
        .then(() => {
          secondSettled = true;
        });
    });
    expect(requireDefined(editorRef.current).getSnapshot().worksheets[0].data[0][0]).toBe('second');
    await act(async () => {
      answers[0]();
      await first;
    });
    await waitFor(() => expect(save).toHaveBeenCalledTimes(2));
    expect(secondSettled).toBe(false);
    expect(requireDefined(editorRef.current).getState().flushing).toBe(true);
    expect(save.mock.calls[1][1].content.worksheets[0].data[0][0]).toBe('second');
    await act(async () => {
      answers[1]();
      await second;
    });
    expect(requireDefined(editorRef.current).getState().dirty).toBe(false);
    expect(requireDefined(editorRef.current).getState().flushing).toBe(false);
  });

  it('commits native input and saves it before history navigation', async () => {
    const { session, save, answers } = await heldSession([['a']]);
    const versions = versionStore();
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ session, versions, workbookId: 'book' }),
    );
    act(() => {
      result.current.setNativeDraft({ x: 0, y: 0, text: 'native' });
      result.current.grid.current = {
        select: vi.fn(),
        getAnchor: () => null,
        releaseKeyboard: vi.fn(),
        commitDraft: vi.fn().mockImplementationOnce(() => {
          result.current.proposeCells([['native']], 0, 0);
          result.current.setNativeDraft(null);
        }),
      };
    });
    let opening!: Promise<unknown>;
    act(() => {
      opening = result.current.openVersion(version);
    });
    await waitFor(() => expect(save).toHaveBeenCalledTimes(1));
    expect(save.mock.calls[0][1].content.worksheets[0].data[0][0]).toBe('native');
    expect(result.current.viewedVersion).toBeNull();
    await act(async () => {
      answers[0]();
      await opening;
    });
    expect(result.current.viewedVersion).toEqual(version);
  });

  it('SE-ADAPTERS-5.1 honors a revoked version capability after a pending save', async () => {
    const { session, save, answers } = await heldSession([['old']]);
    const versions = {
      ...versionStore(),
      create: vi.fn<NonNullable<VersionStoreAdapter['create']>>(async () => ({
        ok: true,
        value: version,
      })),
    };
    const { result, rerender } = renderHook(
      (capabilities) =>
        useSpreadsheetEditor({ session, versions, workbookId: 'book', capabilities }),
      { initialProps: FULL_CAPABILITIES },
    );
    act(() => {
      result.current.proposeCells([['new']], 0, 0);
    });
    let saving!: Promise<boolean>;
    act(() => {
      saving = result.current.saveVersion('Named copy');
    });
    await waitFor(() => expect(save).toHaveBeenCalledOnce());
    rerender({ ...FULL_CAPABILITIES, saveVersion: false });
    await act(async () => {
      answers[0]();
      expect(await saving).toBe(false);
    });
    expect(versions.create).not.toHaveBeenCalled();
    expect(result.current.sheet.data[0][0]).toBe('new');
  });

  it('SE-ADAPTERS-5.1 keeps the current workbook if history access is removed while loading a version', async () => {
    const { session } = await heldSession([['current']]);
    let finish!: (value: HostResult<ReturnType<typeof createWorkbook>>) => void;
    const versions = {
      ...versionStore(),
      load: vi.fn<VersionStoreAdapter['load']>(
        () =>
          new Promise((resolve) => {
            finish = resolve;
          }),
      ),
    };
    const { result, rerender } = renderHook(
      (capabilities) =>
        useSpreadsheetEditor({ session, versions, workbookId: 'book', capabilities }),
      { initialProps: FULL_CAPABILITIES },
    );
    const opening = result.current.openVersion(version);
    await waitFor(() => expect(versions.load).toHaveBeenCalledOnce());
    rerender({ ...FULL_CAPABILITIES, history: false });
    await act(async () => {
      finish({ ok: true, value: createWorkbook([['historical']]) });
      expect(await opening).toBe(false);
    });
    expect(result.current.sheet.data).toEqual([['current']]);
    expect(result.current.viewedVersion).toBeNull();
  });

  it('SE-ADAPTERS-5.1 closes an open version for good when its store, workbook or history access changes', async () => {
    const { session } = await heldSession([['current']]);
    const versions = versionStore();
    const other = versionStore();
    const { result, rerender } = renderHook(
      (props: { versions: typeof versions; workbookId: string; history: boolean }) =>
        useSpreadsheetEditor({
          session,
          versions: props.versions,
          workbookId: props.workbookId,
          capabilities: { ...FULL_CAPABILITIES, history: props.history },
        }),
      { initialProps: { versions, workbookId: 'book', history: true } },
    );
    const initial = { versions, workbookId: 'book', history: true };
    for (const change of [{ history: false }, { workbookId: 'other' }, { versions: other }]) {
      await act(async () => {
        expect(await result.current.openVersion(version)).toBe(true);
      });
      expect(result.current.sheet.data).toEqual([['old']]);
      rerender({ ...initial, ...change });
      expect(result.current.viewedVersion).toBeNull();
      // Restoring the original access does not bring the closed version back.
      rerender(initial);
      expect(result.current.viewedVersion).toBeNull();
      expect(result.current.sheet.data).toEqual([['current']]);
    }
  });

  it('keeps history closed after a refused save or an edit newer than its save', async () => {
    const versions = versionStore();
    const { session, save, answers } = await heldSession([['a']]);
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ session, versions, workbookId: 'book' }),
    );
    act(() => {
      result.current.proposeCells([['b']], 0, 0);
    });
    let refused!: Promise<unknown>;
    act(() => {
      refused = result.current.openVersion(version);
    });
    await waitFor(() => expect(save).toHaveBeenCalledTimes(1));
    await act(async () => {
      answers[0]({ ok: false, error: { kind: 'unavailable', message: 'Save refused' } });
      await refused;
    });
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.notice).toBe('Save refused');
    let opening!: Promise<unknown>;
    act(() => {
      opening = result.current.openVersion(version);
    });
    await waitFor(() => expect(save).toHaveBeenCalledTimes(2));
    act(() => {
      result.current.proposeCells([['later']], 0, 0);
    });
    await act(async () => {
      answers[1]();
      await opening;
    });
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.handle.getState().dirty).toBe(true);
  });

  it('does not manufacture a save while opening history from a pristine session', async () => {
    const versions = versionStore();
    const { session, save } = await heldSession([['a']]);
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ session, versions, workbookId: 'book' }),
    );
    await act(() => result.current.openVersion(version));
    expect(result.current.viewedVersion).toEqual(version);
    expect(save).not.toHaveBeenCalled();
  });

  it('keeps newer edits when a version finishes opening or restoring', async () => {
    const { session } = await heldSession([['current']]);
    let finish!: () => void;
    const pending = new Promise<void>((resolve) => {
      finish = resolve;
    });
    const versions: VersionStoreAdapter = {
      list: async () => ({ ok: true, value: [version] }),
      load: async () => {
        await pending;
        return { ok: true, value: createWorkbook([['old']]) };
      },
      restore: async () => {
        await pending;
        return { ok: true, value: { revision: 'r2', sequence: 2 } };
      },
    };
    const { result } = renderHook(() =>
      useSpreadsheetEditor({ session, versions, workbookId: 'book' }),
    );
    let opening!: Promise<unknown>;
    let restoring!: Promise<unknown>;
    act(() => {
      opening = result.current.openVersion(version);
      restoring = result.current.restoreVersion(version);
    });
    await act(async () => {});
    await act(async () => {
      result.current.proposeCells([['later']], 0, 0);
    });
    await act(async () => {
      finish();
      await expect(opening).resolves.toBe(false);
      await expect(restoring).resolves.toBe(false);
    });
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.sheet.data[0][0]).toBe('later');
    expect(session.status().dirty).toBe(true);
    session.close();
  });
});

it('SE-UI-1.1: keeps local undo when a controlled host returns equivalent metadata in another key order', () => {
  const initial = createWorkbook([['before']]);
  initial.worksheets[0].formats = { A1: { kind: 'number', decimals: 2 } };
  const onChange = vi.fn<(next: typeof initial) => void>();
  const { result, rerender } = renderHook((value) => useSpreadsheetEditor({ value, onChange }), {
    initialProps: initial,
  });
  act(() => {
    result.current.proposeCells([['after']], 0, 0);
  });
  const accepted = structuredClone(onChange.mock.calls[0][0]);
  accepted.worksheets[0].formats = { A1: { decimals: 2, kind: 'number' } };
  rerender(accepted);
  expect(result.current.canUndo).toBe(true);
  act(() => {
    result.current.undo();
  });
  expect(onChange.mock.lastCall?.[0].worksheets[0]).toMatchObject({
    data: [['before']],
    formats: { A1: { decimals: 2, kind: 'number' } },
  });
});

it('SE-SESSION-1.4 protects the stored workbook from recovery actions in Reading mode', async () => {
  const host = createMemoryHost({ workbooks: { book: createWorkbook([['saved']]) } });
  await host.drafts.put('book', {
    content: createWorkbook([['recovered']]),
    baseRevision: 'r1',
    savedAt: '2026-01-01T00:00:00Z',
  });
  const session = createWorkbookSession({
    workbookId: 'book',
    workbooks: host.workbooks,
    drafts: host.drafts,
    autosaveDelay: Infinity,
  });
  await session.ready;
  const keepMine = vi.spyOn(session, 'keepMine');
  const { result } = renderHook(() => useSpreadsheetEditor({ session, mode: 'read' }));
  await act(() => result.current.resolveConflict('mine'));
  expect(keepMine).not.toHaveBeenCalled();

  const editor = render(<SpreadsheetEditor session={session} mode="read" />);
  const restore = editor.getByRole('button', { name: 'Restore changes' }) as HTMLButtonElement;
  expect(restore.disabled).toBe(true);
  editor.rerender(<SpreadsheetEditor session={session} mode="author" />);
  act(() => restore.click());
  expect(session.workbook()?.worksheets[0].data).toEqual([['recovered']]);
  editor.unmount();
  session.close();
});

it('SE-PERF-2.1 keeps the grid in place on chrome rerenders and follows a sparse workbook change', async () => {
  const value = createWorkbook([['one']]);
  const { container, rerender } = render(<SpreadsheetEditor value={value} chrome="minimal" />);
  const cell = () => container.querySelector('table td[data-x="0"][data-y="0"]');
  await waitFor(() => expect(cell()?.textContent).toBe('one'));
  const first = cell();
  rerender(<SpreadsheetEditor value={value} chrome="minimal" onPanelChange={() => {}} />);
  expect(cell()).toBe(first);
  const expanded = structuredClone(value);
  expanded.worksheets[0].style = { AD150: 'font-weight: bold;' };
  rerender(<SpreadsheetEditor value={expanded} chrome="minimal" />);
  await waitFor(() => expect(container.querySelectorAll('table tbody tr')).toHaveLength(150));
  expect(container.querySelector('table thead td:last-child')?.textContent).toBe('AD');
  expect(cell()?.textContent).toBe('one');
});
