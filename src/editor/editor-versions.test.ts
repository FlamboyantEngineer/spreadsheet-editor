// @vitest-environment jsdom
import { act, renderHook, waitFor } from '@testing-library/react';
import { describe, expect, it, vi } from 'vitest';
import type { HostResult, WorkbookVersion } from '../host/adapters.js';
import { FULL_CAPABILITIES } from '../host/capabilities.js';
import { createMemoryHost } from '../host/memory-host.js';
import { createWorkbookSession } from '../host/workbook-session.js';
import { writeCells } from '../model/editing.js';
import { requireDefined } from '../model/require-defined.js';
import { createWorkbook } from '../model/workbook.js';
import type { SpreadsheetEditorProps } from './contracts.js';
import { useSpreadsheetEditor } from './use-editor.js';

async function openVersions(capabilities = FULL_CAPABILITIES) {
  const host = createMemoryHost({
    reader: { id: 'alex', name: 'Alex' },
    workbooks: { book: createWorkbook([['first']]) },
  });
  const session = createWorkbookSession({
    workbooks: host.workbooks,
    workbookId: 'book',
    autosaveDelay: Infinity,
  });
  await session.ready;
  const props: SpreadsheetEditorProps = {
    session,
    versions: host.versions,
    workbookId: 'book',
    identity: host.identity,
    capabilities,
  };
  const rendered = renderHook((current: SpreadsheetEditorProps) => useSpreadsheetEditor(current), {
    initialProps: props,
  });
  const edit = (value: string) =>
    act(() => {
      rendered.result.current.mutate(
        writeCells(rendered.result.current.workbook, [[value]], { sheetId: 'sheet-1', x: 0, y: 0 }),
        'Edit',
      );
    });
  return { host, session, props, edit, ...rendered };
}

describe('SE-ADAPTERS-5.1: saved versions through the version store', () => {
  it('lists versions while the history pane is open and follows the store', async () => {
    const { result, edit } = await openVersions();
    expect(result.current.versionList.versions).toEqual([]);
    act(() => {
      result.current.openPanel('history');
    });
    await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
    expect(result.current.versionList.versions[0]).toMatchObject({ revision: 'r1', label: null });
    edit('second');
    await act(() => result.current.save());
    await waitFor(() =>
      expect(result.current.versionList.versions.map((version) => version.revision)).toEqual([
        'r2',
        'r1',
      ]),
    );
  });

  it('isolates a replacement version store and ignores late refreshes after the history pane closes', async () => {
    const { result, rerender, props, host } = await openVersions();
    act(() => result.current.openPanel('history'));
    await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
    let finish!: (result: HostResult<WorkbookVersion[]>) => void;
    const list = vi.fn(
      () =>
        new Promise<HostResult<WorkbookVersion[]>>((resolve) => {
          finish = resolve;
        }),
    );
    rerender({ ...props, versions: { ...host.versions, list } });
    expect(result.current.versionList.versions).toEqual([]);
    await waitFor(() => expect(list).toHaveBeenCalledOnce());
    const refresh = result.current.versionList.refresh;
    act(() => result.current.setPanelOpen(false));
    await act(async () => {
      finish({ ok: true, value: [] });
    });
    act(refresh);
    expect(list).toHaveBeenCalledOnce();
    expect(result.current.versionList.loading).toBe(false);
  });

  it('opens a version read-only in place of the workbook and returns to the current one', async () => {
    const { result, edit, session } = await openVersions();
    edit('second');
    act(() => {
      result.current.openPanel('history');
    });
    await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
    const first = result.current.versionList.versions[0];
    await act(() => result.current.openVersion(first));
    // Opening a version saves the change made before it.
    expect(session.status()).toMatchObject({ dirty: false, revision: 'r2' });
    expect(result.current.viewedVersion).toEqual(first);
    expect(result.current.sheet.data[0][0]).toBe('first');
    expect(result.current.mode).toBe('read');
    expect(result.current.canEdit).toBe(false);
    expect(result.current.canSaveVersion).toBe(false);
    edit('refused');
    expect(result.current.sheet.data[0][0]).toBe('first');
    expect(session.status().dirty).toBe(false);
    act(() => {
      result.current.returnToCurrent();
    });
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.sheet.data[0][0]).toBe('second');
    expect(result.current.mode).toBe('author');
  });

  it('saves a named version of the saved workbook, renames it and restores another', async () => {
    const { result, edit, session, host } = await openVersions();
    act(() => {
      result.current.openPanel('history');
    });
    edit('second');
    await act(() => result.current.saveVersion('Review copy'));
    await waitFor(() =>
      expect(result.current.versionList.versions.map((version) => version.label)).toEqual([
        'Review copy',
        null,
        null,
      ]),
    );
    const [named, , seed] = result.current.versionList.versions;
    expect(named.author).toBe('alex');
    await act(() => result.current.renameVersion(named, 'Final'));
    await waitFor(() => expect(result.current.versionList.versions[0].label).toBe('Final'));
    await act(() => result.current.openVersion(seed));
    await act(() => result.current.restoreVersion(seed));
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.sheet.data[0][0]).toBe('first');
    expect(session.status()).toMatchObject({ dirty: false });
    const stored = await host.workbooks.load('book');
    expect(stored.ok && stored.value.content.worksheets[0].data[0][0]).toBe('first');
  });

  it('offers only what the capabilities and the store allow, and shows a failed load', async () => {
    const { result, rerender, props, host } = await openVersions({
      ...FULL_CAPABILITIES,
      saveVersion: false,
      edit: false,
    });
    expect(result.current.canSaveVersion).toBe(false);
    expect(result.current.canRenameVersion).toBe(false);
    expect(result.current.canRestoreVersion).toBe(false);
    rerender({ ...props, versions: { list: host.versions.list, load: host.versions.load } });
    expect(result.current.canRenameVersion).toBe(false);
    rerender({ ...props, capabilities: { ...FULL_CAPABILITIES, history: false } });
    act(() => {
      result.current.openPanel('history');
    });
    await Promise.resolve();
    expect(result.current.versionList.versions).toEqual([]);
    rerender(props);
    await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
    await act(() =>
      result.current.openVersion({ ...result.current.versionList.versions[0], revision: 'gone' }),
    );
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.notice).toMatch(/gone/);
  });
});

it.each(['store', 'permission'] as const)(
  'SE-ADAPTERS-5.1 closes the open historical workbook when its %s changes',
  async (kind) => {
    const { props, result, rerender, edit } = await openVersions();
    act(() => result.current.openPanel('history'));
    await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
    const first = result.current.versionList.versions[0];
    edit('current');
    await act(() => result.current.openVersion(first));
    expect(result.current.sheet.data[0][0]).toBe('first');
    rerender(
      kind === 'permission'
        ? { ...props, capabilities: { ...FULL_CAPABILITIES, history: false } }
        : {
            ...props,
            versions: {
              list: async () => ({ ok: true, value: [] }),
              load: async () => ({ ok: false, error: { kind: 'not-found' } }),
            },
          },
    );
    expect(result.current.viewedVersion).toBeNull();
    expect(result.current.handle.getSnapshot().worksheets[0].data[0][0]).toBe('current');
    rerender(props);
    expect(result.current.viewedVersion).toBeNull();
  },
);

it('SE-ADAPTERS-5.1 reports an immediately thrown list error in the History pane', async () => {
  const { result, props, host, rerender } = await openVersions();
  const list = vi.fn(() => {
    throw new Error('Store unavailable');
  });
  rerender({ ...props, versions: { ...host.versions, list } });
  act(() => result.current.openPanel('history'));
  await waitFor(() => expect(result.current.versionList.error).toBe('Store unavailable'));
  expect(result.current.versionList.loading).toBe(false);
});

it('SE-ADAPTERS-5.1 ignores a rename answer belonging to the previous version store', async () => {
  const { result, host, props, rerender } = await openVersions();
  let answer!: (result: HostResult<WorkbookVersion>) => void;
  const rename = vi.fn(
    () =>
      new Promise<HostResult<WorkbookVersion>>((resolve) => {
        answer = resolve;
      }),
  );
  rerender({ ...props, versions: { ...host.versions, rename } });
  act(() => result.current.openPanel('history'));
  await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
  const first = result.current.versionList.versions[0];
  await act(() => result.current.openVersion(first));
  const renaming = result.current.renameVersion(first, 'Old store label');
  rerender(props);
  await act(() => result.current.openVersion(first));
  await act(async () => {
    answer({ ok: true, value: { ...first, label: 'Old store label' } });
    await renaming;
  });
  expect(result.current.viewedVersion?.label).toBe(first.label);
});

it('SE-ADAPTERS-5.1 keeps a successful version visible without showing a superseded load error', async () => {
  const { result, props, host, rerender } = await openVersions();
  let answer!: (result: HostResult<ReturnType<typeof createWorkbook>>) => void;
  const load = vi.fn(host.versions.load).mockImplementationOnce(
    () =>
      new Promise((resolve) => {
        answer = resolve;
      }),
  );
  rerender({ ...props, versions: { ...host.versions, load } });
  act(() => result.current.openPanel('history'));
  await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
  const first = result.current.versionList.versions[0];
  const opening = result.current.openVersion(first);
  await waitFor(() => expect(load).toHaveBeenCalledTimes(1));
  await act(() => result.current.openVersion(first));
  await act(async () => {
    answer({ ok: false, error: { kind: 'unavailable', message: 'Obsolete failure' } });
    expect(await opening).toBe(false);
  });
  expect(result.current.viewedVersion).toEqual(first);
  expect(result.current.notice).toBeNull();
});

it('SE-REVIEW-1.1 falls back to the author ID when directory lookup throws during listing', async () => {
  const { result, props, rerender } = await openVersions();
  const resolvePeople = vi.fn(() => {
    throw new Error('Directory offline');
  });
  rerender({
    ...props,
    identity: {
      ...createMemoryHost().identity,
      currentPerson: () => ({ id: 'other', name: 'Reader' }),
      resolvePeople,
    },
  });
  act(() => result.current.openPanel('history'));
  await waitFor(() => expect(resolvePeople).toHaveBeenCalledWith(['alex']));
  expect(result.current.personName('alex')).toBe('alex');
});

it('SE-ADAPTERS-5.1 preserves a newer version selection after a delayed restore', async () => {
  const { result, props, host, rerender, edit } = await openVersions();
  edit('second');
  await act(() => result.current.save());
  let finish!: () => void;
  const gate = new Promise<void>((resolve) => {
    finish = resolve;
  });
  const restore = vi.fn(async (id: string, revision: string) => {
    await gate;
    return requireDefined(host.versions.restore)(id, revision);
  });
  rerender({ ...props, versions: { ...host.versions, restore } });
  act(() => result.current.openPanel('history'));
  await waitFor(() => expect(result.current.versionList.versions).toHaveLength(2));
  const [newer, older] = result.current.versionList.versions;
  await act(() => result.current.openVersion(older));
  const restoring = result.current.restoreVersion(older);
  await act(() => result.current.openVersion(newer));
  expect(result.current.viewedVersion?.revision).toBe(newer.revision);
  await act(async () => {
    finish();
    await restoring;
  });
  expect(result.current.viewedVersion?.revision).toBe(newer.revision);
});

it('SE-ADAPTERS-5.1 never sends a named save to a replacement version store', async () => {
  const { result, rerender, props, host } = await openVersions();
  const create = vi.fn(requireDefined(host.versions.create));
  const saving = result.current.saveVersion('Requested in the old store');
  rerender({ ...props, versions: { ...host.versions, create } });
  let saved = true;
  await act(async () => {
    saved = await saving;
  });
  expect(create).not.toHaveBeenCalled();
  expect(saved).toBe(false);
});

it('SE-ADAPTERS-5.1 keeps an open-version request with the reader who started it', async () => {
  const { result, rerender, props, host } = await openVersions();
  let complete!: () => void;
  const held = new Promise<void>((resolve) => {
    complete = resolve;
  });
  const load = vi.fn(async (id: string, revision: string) => {
    await held;
    return host.versions.load(id, revision);
  });
  const versions = { ...host.versions, load };
  rerender({ ...props, versions });
  act(() => result.current.openPanel('history'));
  await waitFor(() => expect(result.current.versionList.versions).toHaveLength(1));
  const opening = result.current.openVersion(result.current.versionList.versions[0]);
  await waitFor(() => expect(load).toHaveBeenCalledOnce());
  const identity = createMemoryHost({ reader: { id: 'new', name: 'New reader' } }).identity;
  rerender({ ...props, versions, identity });
  await act(async () => {
    complete();
    await opening;
  });
  expect(result.current.viewedVersion).toBeNull();
});
