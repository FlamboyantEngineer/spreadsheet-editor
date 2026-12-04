import { afterEach, describe, expect, it, vi } from 'vitest';
import type { WorkbookChangeContext } from '../model/operations.js';
import { requireDefined } from '../model/require-defined.js';
import { createWorkbook, type Workbook } from '../model/workbook.js';
import type { HostResult, SavedState, WorkbookSave, WorkbookStoreAdapter } from './adapters.js';
import { createMemoryHost } from './memory-host.js';
import { createWorkbookSession, type WorkbookSession } from './workbook-session.js';

let counter = 0;
function change(session: WorkbookSession, value: string, transactionId = `t${++counter}`) {
  const next = createWorkbook([[value]]);
  const context: WorkbookChangeContext = {
    transactionId,
    source: 'user',
    baseline: requireDefined(session.workbook()),
    operations: [],
  };
  session.change(next, context);
  return transactionId;
}

/** A store whose saves wait until the test answers them. */
function heldStore(inner: WorkbookStoreAdapter) {
  const held: { save: WorkbookSave; answer: () => Promise<void> }[] = [];
  const store: WorkbookStoreAdapter = {
    load: (id, signal) => inner.load(id, signal),
    subscribe: inner.subscribe?.bind(inner),
    save: (id, save) =>
      new Promise<HostResult<SavedState>>((resolve) => {
        held.push({ save, answer: async () => resolve(await inner.save(id, save)) });
      }),
  };
  return { store, held };
}

function host() {
  return createMemoryHost({ workbooks: { book: createWorkbook([['0']]) } });
}

afterEach(() => vi.useRealTimers());

describe('SE-SESSION-1.1: opening a stored workbook', () => {
  it.each(['opening', 'notification', 'discard'] as const)(
    'retains a newer %s read overtaken by a local edit before the next discard',
    async (source) => {
      const memory = host();
      const replica = (sequence: number) => ({
        ok: true as const,
        value: {
          id: 'book',
          revision: 'r' + sequence,
          sequence,
          content: createWorkbook([[sequence]]),
        },
      });
      let release = () => {};
      const held = new Promise<ReturnType<typeof replica>>((resolve) => {
        release = () => resolve(replica(5));
      });
      const load = vi.fn<WorkbookStoreAdapter['load']>().mockResolvedValue(replica(2));
      if (source === 'opening') load.mockReturnValueOnce(held);
      else load.mockResolvedValueOnce(replica(1)).mockReturnValueOnce(held);
      let notify = (_state: SavedState) => {};
      const session = createWorkbookSession({
        workbookId: 'book',
        autosaveDelay: Infinity,
        workbooks: {
          load,
          save: memory.workbooks.save,
          subscribe: (_id, listener) => {
            notify = listener;
            return () => {};
          },
        },
      });
      try {
        let observing: Promise<unknown> = session.ready;
        if (source === 'opening') await session.takeStored();
        else {
          await session.ready;
          if (source === 'notification') notify({ revision: 'r2', sequence: 2 });
          else
            observing = session.takeStored().then(
              () => expect.unreachable('a changed stored workbook rejects'),
              (cause: unknown) =>
                expect(cause).toMatchObject({ message: expect.stringContaining('changed') }),
            );
          await vi.waitFor(() => expect(load).toHaveBeenCalledTimes(2));
        }
        change(session, 'local');
        release();
        await observing;
        await new Promise((resolve) => {
          setTimeout(resolve, 0);
        });
        await expect(session.takeStored()).rejects.toThrow('older');
        expect(session.workbook()?.worksheets[0].data).toEqual([['local']]);
        expect(session.status().dirty).toBe(true);
        load.mockResolvedValue(replica(5));
        await session.takeStored();
        expect(session.status().revision).toBe('r5');
      } finally {
        release();
        session.close();
      }
    },
  );

  it('keeps an unopened workbook unavailable after a failed explicit reload', async () => {
    const memory = host();
    const session = createWorkbookSession({ workbookId: 'missing', workbooks: memory.workbooks });
    try {
      expect(await session.ready).toBe(false);
      await expect(session.takeStored()).rejects.toThrow();
      expect(session.status()).toMatchObject({
        phase: 'unavailable',
        error: { kind: 'not-found' },
      });
    } finally {
      session.close();
    }
  });

  it('can still Keep Mine after the competing Take Stored read fails', async () => {
    const memory = host();
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: memory.workbooks,
      autosaveDelay: Infinity,
    });
    try {
      await session.ready;
      change(session, 'mine');
      await memory.workbooks.save('book', {
        baseRevision: 'r1',
        content: createWorkbook([['theirs']]),
      });
      await expect(session.save()).rejects.toThrow();
      memory.memory.failNext('load', { kind: 'unavailable' });
      await expect(session.takeStored()).rejects.toThrow();
      expect(session.status()).toMatchObject({ phase: 'conflict', dirty: true });
      await session.keepMine();
      expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r3', dirty: false });
      expect(await memory.workbooks.load('book')).toMatchObject({
        value: { content: { worksheets: [{ data: [['mine']] }] } },
      });
    } finally {
      session.close();
    }
  });

  it('ignores a late callback from the store subscription retired after an opening failure', async () => {
    const memory = host();
    memory.memory.failNext('load', { kind: 'unavailable' });
    const observers: ((state: SavedState) => void)[] = [];
    const load = vi.fn(memory.workbooks.load);
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: {
        load,
        save: memory.workbooks.save,
        subscribe: (_id, listener) => {
          observers.push(listener);
          return () => {};
        },
      },
      autosaveDelay: Infinity,
    });
    try {
      expect(await session.ready).toBe(false);
      await session.takeStored();
      expect(observers).toHaveLength(2);
      observers[0]({ revision: 'r9', sequence: 9 });
      await new Promise((resolve) => {
        setTimeout(resolve, 0);
      });
      expect(load).toHaveBeenCalledTimes(2);
      change(session, 'local');
      await session.takeStored();
      expect(session.status().dirty).toBe(false);
    } finally {
      session.close();
    }
  });

  it('catches up when a notified revision is initially ahead of the store read', async () => {
    const memory = host();
    const older = await memory.workbooks.load('book');
    const load = vi
      .fn(memory.workbooks.load)
      .mockResolvedValueOnce(older)
      .mockResolvedValueOnce(older);
    const session = createWorkbookSession({
      workbooks: { ...memory.workbooks, load },
      workbookId: 'book',
    });
    try {
      await session.ready;
      await memory.workbooks.save('book', {
        baseRevision: 'r1',
        content: createWorkbook([['remote']]),
      });
      await new Promise((resolve) => {
        setTimeout(resolve, 0);
      });
      expect(session.status().revision).toBe('r2');
      expect(load).toHaveBeenCalledTimes(3);
    } finally {
      session.close();
    }
  });
  it('keeps an intermediate clean reload when a newer notification precedes a failed opening', async () => {
    const memory = host();
    const oldest = await memory.workbooks.load('book');
    await memory.workbooks.save('book', {
      baseRevision: 'r1',
      content: createWorkbook([['second']]),
    });
    const second = await memory.workbooks.load('book');
    let release = () => {};
    const opening = new Promise<void>((resolve) => {
      release = resolve;
    });
    const load = vi
      .fn(memory.workbooks.load)
      .mockImplementationOnce(async () => {
        await opening;
        return { ok: false, error: { kind: 'unavailable' } };
      })
      .mockResolvedValueOnce(second)
      .mockResolvedValue(oldest);
    const session = createWorkbookSession({
      workbooks: { ...memory.workbooks, load },
      workbookId: 'book',
    });
    try {
      await memory.workbooks.save('book', {
        baseRevision: 'r2',
        content: createWorkbook([['third']]),
      });
      await session.takeStored();
      expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r2' });
      release();
      expect(await session.ready).toBe(true);
      expect(session.workbook()?.worksheets[0].data).toEqual([['second']]);
    } finally {
      release();
      session.close();
    }
  });
  it('honors subscriptions and lifecycle saves after explicitly recovering from a failed opening', async () => {
    const memory = host();
    memory.memory.failNext('load', { kind: 'unavailable' });
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      lifecycle: memory.lifecycle,
      autosaveDelay: Infinity,
    });
    try {
      expect(await session.ready).toBe(false);
      await session.takeStored();
      await memory.workbooks.save('book', {
        baseRevision: 'r1',
        content: createWorkbook([['remote']]),
      });
      await new Promise((resolve) => {
        setTimeout(resolve, 0);
      });
      expect(session.status().revision).toBe('r2');
      change(session, 'mine');
      memory.memory.emitLifecycle('hidden');
      await new Promise((resolve) => {
        setTimeout(resolve, 0);
      });
      expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r3' });
    } finally {
      session.close();
    }
  });
  it('stops delivering to retired listeners during a synchronous session notification', async () => {
    const memory = host();
    const session = createWorkbookSession({ workbooks: memory.workbooks, workbookId: 'book' });
    await session.ready;
    const obsolete = vi.fn();
    const stopFirst = session.subscribe(() => stopSecond());
    const stopSecond = session.subscribe(obsolete);
    change(session, 'local');
    stopFirst();
    session.close();
    expect(obsolete).not.toHaveBeenCalled();
  });
  it('settles opening on close even if the store ignores cancellation', async () => {
    const memory = host();
    let release = () => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: {
        ...memory.workbooks,
        load: async (id) => {
          await held;
          return memory.workbooks.load(id);
        },
      },
    });
    try {
      session.close();
      await expect(
        Promise.race([
          session.ready,
          new Promise((resolve) => {
            setTimeout(() => resolve('pending'), 0);
          }),
        ]),
      ).resolves.toBe(false);
    } finally {
      release();
    }
  });
  it('retires an opening recovery read when Take Stored clears the draft', async () => {
    const memory = host();
    let release = () => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    await memory.drafts.put('book', {
      content: createWorkbook([['obsolete']]),
      baseRevision: 'r1',
      savedAt: 'earlier',
    });
    const get = vi.fn(async (id: string) => {
      const before = await memory.drafts.get(id);
      await held;
      return before;
    });
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      drafts: { ...memory.drafts, get },
    });
    try {
      await vi.waitFor(() => expect(get).toHaveBeenCalledOnce());
      await session.takeStored();
      release();
      await session.ready;
      expect(session.draft()).toBeNull();
      expect(session.restoreDraft()).toBe(false);
    } finally {
      release();
      session.close();
    }
  });
  it('an opening load cannot roll back a newer Take Stored revision', async () => {
    const memory = host();
    let release = () => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    const load = vi.fn<WorkbookStoreAdapter['load']>(async (id) => {
      const result = await memory.workbooks.load(id);
      if (load.mock.calls.length === 1) await held;
      return result;
    });
    const session = createWorkbookSession({
      workbooks: { load, save: memory.workbooks.save },
      workbookId: 'book',
    });
    try {
      await memory.workbooks.save('book', {
        baseRevision: 'r1',
        content: createWorkbook([['newer']]),
      });
      const taking = session.takeStored();
      await new Promise((resolve) => {
        setTimeout(resolve, 0);
      });
      release();
      await Promise.all([taking, session.ready]);
      expect(session.status().revision).toBe('r2');
      expect(session.workbook()?.worksheets[0].data).toEqual([['newer']]);
    } finally {
      release();
      session.close();
    }
  });
  it('keeps a newer opening when an earlier stored copy arrives last', async () => {
    const memory = host();
    const older = await memory.workbooks.load('book');
    await memory.workbooks.save('book', {
      baseRevision: 'r1',
      content: createWorkbook([['newer']]),
    });
    const newer = await memory.workbooks.load('book');
    let finishOpening = () => {},
      finishExplicit = () => {};
    const opening = new Promise<typeof newer>((resolve) => {
      finishOpening = () => resolve(newer);
    });
    const explicit = new Promise<typeof older>((resolve) => {
      finishExplicit = () => resolve(older);
    });
    const load = vi
      .fn<WorkbookStoreAdapter['load']>()
      .mockReturnValueOnce(opening)
      .mockReturnValueOnce(explicit);
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { load, save: memory.workbooks.save },
    });
    try {
      const take = session.takeStored();
      await vi.waitFor(() => expect(load).toHaveBeenCalledTimes(2));
      finishOpening();
      await session.ready;
      expect(session.status().revision).toBe('r2');
      finishExplicit();
      await take;
      expect(session.status().revision).toBe('r2');
      expect(session.workbook()?.worksheets[0].data).toEqual([['newer']]);
      expect(load).toHaveBeenCalledTimes(2);
    } finally {
      session.close();
    }
  });
  it.each([true, false])(
    'rechecks a stale discard before dropping dirty edits (store catches up: %s)',
    async (catchesUp) => {
      const memory = host();
      const older = await memory.workbooks.load('book');
      await memory.workbooks.save('book', {
        baseRevision: 'r1',
        content: createWorkbook([['newer']]),
      });
      const newer = await memory.workbooks.load('book');
      const load = vi
        .fn<WorkbookStoreAdapter['load']>()
        .mockResolvedValueOnce(newer)
        .mockResolvedValueOnce(older)
        .mockResolvedValue(catchesUp ? newer : older);
      const session = createWorkbookSession({
        workbookId: 'book',
        workbooks: { load, save: memory.workbooks.save },
        autosaveDelay: Infinity,
      });
      try {
        await session.ready;
        change(session, 'local');
        if (catchesUp) await session.takeStored();
        else await expect(session.takeStored()).rejects.toThrow('older');
        expect(load).toHaveBeenCalledTimes(3);
        expect(session.status()).toMatchObject({ revision: 'r2', dirty: !catchesUp });
        expect(session.workbook()?.worksheets[0].data).toEqual([[catchesUp ? 'newer' : 'local']]);
      } finally {
        session.close();
      }
    },
  );
  it('shares a pending reload across a burst of saved revisions and catches up to the latest', async () => {
    const memory = host();
    let release = () => {};
    const pending = new Promise<void>((resolve) => {
      release = resolve;
    });
    const load = vi.fn<WorkbookStoreAdapter['load']>(async (id, signal) => {
      const value = await memory.workbooks.load(id, signal);
      await pending;
      return value;
    });
    let opening = true;
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: {
        ...memory.workbooks,
        load: (id, signal) => (opening ? memory.workbooks.load(id, signal) : load(id, signal)),
      },
    });
    await session.ready;
    opening = false;
    for (let version = 1; version <= 12; version++) {
      await memory.workbooks.save('book', {
        baseRevision: `r${version}`,
        content: createWorkbook([[String(version)]]),
      });
    }
    expect(load).toHaveBeenCalledTimes(1);
    release();
    await vi.waitFor(() => expect(session.status().revision).toBe('r13'));
    expect(load).toHaveBeenCalledTimes(2);
    expect(session.workbook()?.worksheets[0].data).toEqual([['12']]);
    session.close();
  });
  it('catches a newer save while the first load is in flight and marks a prior draft stale', async () => {
    const memory = host();
    await memory.drafts.put('book', {
      content: createWorkbook([['draft']]),
      baseRevision: 'r1',
      savedAt: '2026-11-29T10:00:00Z',
    });
    let release = () => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    const load: WorkbookStoreAdapter['load'] = async (id) => {
      const answer = await memory.workbooks.load(id);
      await held;
      return answer;
    };
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { ...memory.workbooks, load },
      drafts: memory.drafts,
    });
    await memory.workbooks.save('book', {
      content: createWorkbook([['remote']]),
      baseRevision: 'r1',
    });
    release();
    expect(await session.ready).toBe(true);
    expect(session.status().revision).toBe('r2');
    expect(session.workbook()?.worksheets[0].data).toEqual([['remote']]);
    expect(session.draft()).toMatchObject({ baseRevision: 'r1', stale: true });
    session.close();
  });
  it('loads the workbook at its revision and reports a missing one', async () => {
    const memory = host();
    const session = createWorkbookSession({ workbooks: memory.workbooks, workbookId: 'book' });
    expect(session.status().phase).toBe('loading');
    expect(await session.ready).toBe(true);
    expect(session.workbook()?.worksheets[0].data).toEqual([['0']]);
    expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r1', dirty: false });
    const missing = createWorkbookSession({ workbooks: memory.workbooks, workbookId: 'gone' });
    expect(await missing.ready).toBe(false);
    expect(missing.status()).toMatchObject({ phase: 'unavailable', error: { kind: 'not-found' } });
  });
});

describe('SE-SESSION-1.2: causal save coverage', () => {
  it('protects a dirty discard with the revision read for an unsuccessful Keep Mine', async () => {
    const memory = host();
    const older = await memory.workbooks.load('book');
    const load = vi.fn(memory.workbooks.load);
    const save = vi
      .fn(memory.workbooks.save)
      .mockResolvedValueOnce({ ok: false, error: { kind: 'conflict' } })
      .mockResolvedValueOnce({ ok: false, error: { kind: 'unavailable' } });
    const session = createWorkbookSession({
      workbooks: { load, save },
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    try {
      await session.ready;
      change(session, 'local');
      await memory.workbooks.save('book', {
        baseRevision: 'r1',
        content: createWorkbook([['remote']]),
      });
      await expect(session.save()).rejects.toThrow('conflict');
      await expect(session.keepMine()).rejects.toThrow('unavailable');
      expect(save).toHaveBeenLastCalledWith(
        'book',
        expect.objectContaining({ baseRevision: 'r2' }),
      );
      load.mockResolvedValue(older);
      await expect(session.takeStored()).rejects.toThrow('older');
      expect(session.status().dirty).toBe(true);
      expect(session.workbook()?.worksheets[0].data).toEqual([['local']]);
      load.mockImplementation(memory.workbooks.load);
      await session.takeStored();
      expect(session.status()).toMatchObject({ revision: 'r2', dirty: false });
    } finally {
      session.close();
    }
  });
  it.each(['conflict', 'announcement'])(
    'keeps local edits when Take Stored returns older data than the %s',
    async (known) => {
      const memory = host();
      const older = await memory.workbooks.load('book');
      const load = vi.fn<WorkbookStoreAdapter['load']>().mockResolvedValue(older);
      const workbooks: WorkbookStoreAdapter = {
        load,
        save: memory.workbooks.save,
        ...(known === 'announcement' ? { subscribe: memory.workbooks.subscribe } : {}),
      };
      const session = createWorkbookSession({
        workbooks,
        workbookId: 'book',
        autosaveDelay: Infinity,
      });
      try {
        await session.ready;
        change(session, 'local');
        await memory.workbooks.save('book', {
          baseRevision: 'r1',
          content: createWorkbook([['remote']]),
        });
        if (known === 'conflict') await expect(session.save()).rejects.toThrow();
        await expect(session.takeStored()).rejects.toThrow('older');
        expect(session.workbook()?.worksheets[0].data).toEqual([['local']]);
        expect(session.status().dirty).toBe(true);
        load.mockImplementation(memory.workbooks.load);
        await session.takeStored();
        expect(session.status()).toMatchObject({ revision: 'r2', dirty: false });
        expect(session.workbook()?.worksheets[0].data).toEqual([['remote']]);
      } finally {
        session.close();
      }
    },
  );
  it('waits for finite autosave and recovery delays beyond the native timer limit', async () => {
    vi.useFakeTimers();
    const memory = host(),
      limit = 2 ** 31 - 1;
    const save = vi.fn(memory.workbooks.save),
      put = vi.fn(memory.drafts.put);
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { ...memory.workbooks, save },
      drafts: { ...memory.drafts, put },
      draftDelay: limit + 16,
      autosaveDelay: limit + 32,
    });
    try {
      await session.ready;
      change(session, 'later');
      await vi.advanceTimersByTimeAsync(limit + 15);
      expect(put).not.toHaveBeenCalled();
      expect(save).not.toHaveBeenCalled();
      await vi.advanceTimersByTimeAsync(1);
      expect(put).toHaveBeenCalledOnce();
      expect(save).not.toHaveBeenCalled();
      await vi.advanceTimersByTimeAsync(16);
      expect(save).toHaveBeenCalledOnce();
    } finally {
      session.close();
    }
  });
  it('never applies a save receipt after closing between asynchronous continuations', async () => {
    for (let turns = 0; turns < 8; turns++) {
      const memory = host();
      let answerSave = () => {};
      const save: WorkbookStoreAdapter['save'] = () =>
        new Promise((resolve) => {
          answerSave = () => resolve({ ok: true, value: { revision: 'r2', sequence: 2 } });
        });
      const session = createWorkbookSession({
        workbooks: { load: memory.workbooks.load, save },
        workbookId: 'book',
        autosaveDelay: Infinity,
      });
      await session.ready;
      change(session, 'mine');
      const completed = session.save().then(
        () => true,
        () => false,
      );
      answerSave();
      for (let turn = 0; turn < turns; turn++) await Promise.resolve();
      const atClose = session.getSnapshot();
      session.close();
      expect(await completed).toBe(atClose.status.phase === 'saved');
      expect(session.getSnapshot()).toBe(atClose);
    }
  });
  it('releases waiting Save and Flush callers on close while the store is writing', async () => {
    const memory = host();
    const { store, held } = heldStore(memory.workbooks);
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: store,
      autosaveDelay: Infinity,
    });
    await session.ready;
    change(session, 'mine');
    const callers = Promise.allSettled([session.save(), session.flush()]);
    session.close();
    try {
      const result = await Promise.race([
        callers,
        new Promise((resolve) => {
          setTimeout(() => resolve('pending'), 0);
        }),
      ]);
      expect(result).toEqual(
        Array.from({ length: 2 }, () => ({
          status: 'rejected',
          reason: expect.objectContaining({ message: expect.stringContaining('closed') }),
        })),
      );
    } finally {
      await held[0].answer();
    }
    expect(session.status().revision).toBe('r1');
  });
  it('shows a newer save announced while Take Stored was loading the previous revision', async () => {
    const memory = host();
    let release = () => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    const load = vi.fn<WorkbookStoreAdapter['load']>(async (id, signal) => {
      const value = await memory.workbooks.load(id, signal);
      if (load.mock.calls.length === 2) await held;
      return value;
    });
    const session = createWorkbookSession({
      workbooks: { ...memory.workbooks, load },
      workbookId: 'book',
    });
    await session.ready;
    change(session, 'discarded');
    const taking = session.takeStored();
    await vi.waitFor(() => expect(load).toHaveBeenCalledTimes(2));
    await memory.workbooks.save('book', {
      content: createWorkbook([['newer']]),
      baseRevision: 'r1',
    });
    release();
    await taking;
    expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r2' });
    expect(session.workbook()?.worksheets[0].data).toEqual([['newer']]);
    session.close();
  });

  it('waits for Take Stored before saving and never re-saves the discarded data', async () => {
    const memory = host();
    let finish!: () => void;
    const pending = new Promise<void>((resolve) => {
      finish = resolve;
    });
    const load = vi.fn<WorkbookStoreAdapter['load']>(async (id, signal) => {
      const stored = await memory.workbooks.load(id, signal);
      if (load.mock.calls.length > 1) await pending;
      return stored;
    });
    const save = vi.fn(memory.workbooks.save);
    const session = createWorkbookSession({
      workbooks: { load, save },
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    change(session, 'discarded');
    const choosing = session.takeStored();
    await vi.waitFor(() => expect(load).toHaveBeenCalledTimes(2));
    const saving = session.save();
    await Promise.resolve();
    expect(save).not.toHaveBeenCalled();
    finish();
    await Promise.all([choosing, saving]);
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false });
    expect(session.workbook()?.worksheets[0].data).toEqual([['0']]);
    expect(save).not.toHaveBeenCalled();
    session.close();
  });

  it('joins a save from a synchronous saving subscriber', async () => {
    const memory = host();
    const save = vi.fn(memory.workbooks.save);
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { ...memory.workbooks, save },
    });
    await session.ready;
    change(session, 'mine');
    let joined: Promise<void> | undefined;
    const unsubscribe = session.subscribe(() => {
      if (session.status().phase === 'saving') {
        unsubscribe();
        joined = session.save();
      }
    });
    await session.save();
    await joined;
    expect(save).toHaveBeenCalledTimes(1);
    expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r2', dirty: false });
    session.close();
  });

  it.each(['before', 'after'])(
    'takes the stored revision when a receipt arrives %s a conflicting save answers',
    async (when) => {
      const memory = host();
      const { store, held } = heldStore(memory.workbooks);
      const session = createWorkbookSession({
        workbooks: store,
        workbookId: 'book',
        autosaveDelay: Infinity,
      });
      await session.ready;
      const id = change(session, 'mine');
      const saving = session.save();
      await memory.workbooks.save('book', {
        content: createWorkbook([['mine']]),
        baseRevision: 'r1',
      });
      if (when === 'before') session.acknowledge(id);
      await held[0].answer();
      if (when === 'after') {
        await expect(saving).rejects.toThrow();
        session.acknowledge(id);
      } else await saving;
      expect(session.status()).toMatchObject({ phase: 'saved', dirty: false, revision: 'r2' });
      change(session, 'next edit');
      const next = session.save();
      expect(held[1].save.baseRevision).toBe('r2');
      await held[1].answer();
      await next;
      session.close();
    },
  );

  it('keeps a partial acknowledgement in conflict and resolves an overwrite without a supplied current snapshot', async () => {
    const memory = host();
    const save: WorkbookStoreAdapter['save'] = async (id, request) => {
      const response = await memory.workbooks.save(id, request);
      return response.ok ? response : { ok: false, error: { kind: response.error.kind } };
    };
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { ...memory.workbooks, save },
      autosaveDelay: Infinity,
    });
    await session.ready;
    const first = change(session, 'first');
    change(session, 'second');
    await memory.workbooks.save('book', {
      content: createWorkbook([['remote']]),
      baseRevision: 'r1',
    });
    await expect(session.save()).rejects.toThrow();
    session.acknowledge(first);
    expect(session.status()).toMatchObject({ phase: 'conflict', dirty: true });
    await expect(session.save()).rejects.toThrow();
    await session.keepMine();
    expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r3', dirty: false });
    const stored = await memory.workbooks.load('book');
    expect(stored.ok && stored.value.content.worksheets[0].data).toEqual([['second']]);
    session.close();
  });
  it('keeps an edit made while a save is in flight dirty after that save answers', async () => {
    const memory = host();
    const { store, held } = heldStore(memory.workbooks);
    const session = createWorkbookSession({
      workbooks: store,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    change(session, '1');
    const first = session.save();
    expect(session.status().phase).toBe('saving');
    change(session, '2');
    await held[0].answer();
    await first;
    expect(held[0].save.content.worksheets[0].data).toEqual([['1']]);
    expect(session.status()).toMatchObject({ phase: 'dirty', dirty: true, revision: 'r2' });
    const second = session.save();
    await held[1].answer();
    await second;
    expect(held[1].save).toMatchObject({ baseRevision: 'r2' });
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false, revision: 'r3' });
  });

  it('covers comment-only changes like any other transaction', async () => {
    const memory = host();
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    const next: Workbook = { ...requireDefined(session.workbook()), comments: [] };
    next.comments = [
      {
        id: 'c',
        sheetId: 'sheet-1',
        range: 'A1',
        state: 'open',
        entries: [{ id: 'c', author: 'reader', text: 'Note', createdAt: '2026-11-15T12:00:00Z' }],
      },
    ];
    session.change(next, {
      transactionId: 'comment',
      source: 'user',
      baseline: requireDefined(session.workbook()),
      operations: [],
    });
    expect(session.status().dirty).toBe(true);
    await session.save();
    expect(session.status().dirty).toBe(false);
    const loaded = await memory.workbooks.load('book');
    expect(loaded.ok && loaded.value.content.comments?.[0].id).toBe('c');
  });

  it('clears only through an acknowledged transaction; unknown and repeated receipts clear nothing', async () => {
    const memory = host();
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    const first = change(session, '1');
    change(session, '2');
    session.acknowledge('unknown');
    expect(session.status().dirty).toBe(true);
    session.acknowledge(first);
    expect(session.status().dirty).toBe(true);
    session.acknowledge(first);
    expect(session.status().dirty).toBe(true);
    const third = change(session, '3');
    session.acknowledge(third);
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false });
  });

  it.each([false, true])(
    'stops retrying an acknowledged autosave, with a later edit: %s',
    async (later) => {
      vi.useFakeTimers();
      const memory = host();
      memory.memory.failNext('save', { kind: 'unavailable' });
      const save = vi.fn(memory.workbooks.save);
      const session = createWorkbookSession({
        workbookId: 'book',
        workbooks: { ...memory.workbooks, save },
        lifecycle: memory.lifecycle,
        autosaveDelay: Infinity,
      });
      try {
        await session.ready;
        const accepted = change(session, 'accepted');
        memory.memory.emitLifecycle('hidden');
        await vi.advanceTimersByTimeAsync(0);
        if (later) change(session, 'later');
        session.acknowledge(accepted);
        await vi.advanceTimersByTimeAsync(500);
        expect(save).toHaveBeenCalledTimes(1);
        expect(session.status()).toMatchObject({ phase: later ? 'dirty' : 'saved', dirty: later });
        if (later) {
          await session.flush();
          expect(save).toHaveBeenCalledTimes(2);
          expect(save.mock.calls[1][1].content.worksheets[0].data).toEqual([['later']]);
        }
      } finally {
        session.close();
      }
    },
  );
  it('retries an unavailable store while autosaving, keeping newer edits dirty', async () => {
    vi.useFakeTimers();
    const memory = host();
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      autosaveDelay: 10,
    });
    await session.ready;
    memory.memory.failNext('save', { kind: 'unavailable' });
    change(session, '1');
    await vi.advanceTimersByTimeAsync(10);
    expect(session.status().phase).toBe('saving');
    change(session, '2');
    await vi.advanceTimersByTimeAsync(510);
    // The retried save covered only '1'; the edit after it took a save of its own.
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false, revision: 'r3' });
    const loaded = await memory.workbooks.load('book');
    expect(loaded.ok && loaded.value.content.worksheets[0].data).toEqual([['2']]);
  });

  it('SE-SESSION-1.2: cancels a pending retry when the session closes', async () => {
    vi.useFakeTimers();
    const memory = host();
    const save = vi.fn<WorkbookStoreAdapter['save']>(async () => ({
      ok: false,
      error: { kind: 'unavailable' },
    }));
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { ...memory.workbooks, save },
      autosaveDelay: 10,
    });
    await session.ready;
    change(session, 'pending');
    await vi.advanceTimersByTimeAsync(10);
    const joined = session.flush().catch((error: unknown) => error);
    session.close();
    expect(vi.getTimerCount()).toBe(0);
    expect(await joined).toMatchObject({ message: 'The workbook session has closed.' });
    expect(save).toHaveBeenCalledTimes(1);
  });

  it.each([-3600000, 3600000])(
    'keeps the autosave retry window when the wall clock changes by %i ms',
    async (jump) => {
      vi.useFakeTimers();
      const memory = host();
      const save = vi
        .fn<WorkbookStoreAdapter['save']>()
        .mockResolvedValue({ ok: false, error: { kind: 'unavailable' } });
      const session = createWorkbookSession({
        workbookId: 'book',
        workbooks: { ...memory.workbooks, save },
        autosaveDelay: 0,
      });
      try {
        await session.ready;
        change(session, 'local');
        await vi.advanceTimersByTimeAsync(1000);
        vi.setSystemTime(Date.now() + jump);
        await vi.advanceTimersByTimeAsync(1000);
        expect(session.status().phase).toBe('saving');
        await vi.advanceTimersByTimeAsync(28001);
        expect(session.status()).toMatchObject({ phase: 'error', dirty: true });
      } finally {
        session.close();
      }
    },
  );

  it('SE-SESSION-1.2: finishes unavailable autosaves within the retry window', async () => {
    vi.useFakeTimers();
    const memory = host();
    const save = vi.fn<WorkbookStoreAdapter['save']>(async () => ({
      ok: false,
      error: { kind: 'unavailable' },
    }));
    const session = createWorkbookSession({
      workbookId: 'book',
      workbooks: { ...memory.workbooks, save },
      autosaveDelay: 10,
    });
    await session.ready;
    change(session, 'pending');
    await vi.advanceTimersByTimeAsync(30_010);
    expect(session.status()).toMatchObject({ phase: 'error', dirty: true });
    expect(save.mock.calls.length).toBeGreaterThan(1);
    expect(vi.getTimerCount()).toBe(0);
    session.close();
  });

  it('stops on a manual save failure and on a conflict, then keeps mine or takes the stored one', async () => {
    const memory = host();
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    change(session, '1');
    memory.memory.failNext('save', { kind: 'unavailable', message: 'Offline' });
    await expect(session.save()).rejects.toThrow('Offline');
    expect(session.status()).toMatchObject({ phase: 'error', dirty: true });
    await memory.workbooks.save('book', {
      content: createWorkbook([['other']]),
      baseRevision: 'r1',
    });
    await expect(session.save()).rejects.toThrow('changed');
    expect(session.status()).toMatchObject({ phase: 'conflict', dirty: true });
    await expect(session.save()).rejects.toThrow();
    await session.keepMine();
    expect(session.status()).toMatchObject({ phase: 'saved', revision: 'r3' });
    await memory.workbooks.save('book', { content: createWorkbook([['x']]), baseRevision: 'r3' });
    change(session, '2');
    await expect(session.save()).rejects.toThrow();
    await session.takeStored();
    expect(session.workbook()?.worksheets[0].data).toEqual([['x']]);
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false, revision: 'r4' });
  });

  it('SE-SESSION-1.2: retains a failed-save state through edits until an explicit retry', async () => {
    vi.useFakeTimers();
    const memory = host();
    const save = vi.spyOn(memory.workbooks, 'save');
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      autosaveDelay: 10,
      lifecycle: memory.lifecycle,
    });
    await session.ready;
    change(session, 'first');
    memory.memory.failNext('save', { kind: 'unavailable', message: 'Offline' });
    await expect(session.save()).rejects.toThrow('Offline');
    change(session, 'later');
    expect(session.status()).toMatchObject({
      phase: 'error',
      dirty: true,
      error: { message: 'Offline' },
    });
    memory.memory.emitLifecycle('hidden');
    await vi.advanceTimersByTimeAsync(1000);
    expect(save).toHaveBeenCalledTimes(1);
    expect(session.status().phase).toBe('error');
    await session.save();
    expect(save).toHaveBeenCalledTimes(2);
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false, error: null });
    session.close();
  });

  it('flushes pending edits and shows other saves only while clean', async () => {
    const memory = host();
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    change(session, '1');
    await memory.workbooks.save('book', {
      content: createWorkbook([['other']]),
      baseRevision: 'r1',
    });
    await Promise.resolve();
    expect(session.workbook()?.worksheets[0].data).toEqual([['1']]);
    await session.takeStored();
    change(session, '2');
    await session.flush();
    expect(session.status()).toMatchObject({ phase: 'saved', dirty: false, revision: 'r3' });
    await memory.workbooks.save('book', {
      content: createWorkbook([['later']]),
      baseRevision: 'r3',
    });
    await vi.waitFor(() => expect(session.workbook()?.worksheets[0].data).toEqual([['later']]));
    expect(session.status().revision).toBe('r4');
  });
});

describe('SE-SESSION-1.3: drafts across a reload', () => {
  it('opens the stored workbook when the optional recovery reader throws', async () => {
    const memory = host();
    const session = createWorkbookSession({
      ...memory,
      workbookId: 'book',
      drafts: {
        ...memory.drafts,
        get: () => {
          throw new Error('Draft store unavailable');
        },
      },
    });
    expect(await session.ready).toBe(true);
    expect(session.status().phase).toBe('saved');
    expect(session.draft()).toBeNull();
    session.close();
  });
  it('keeps a later draft on the revision produced by an earlier save', async () => {
    vi.useFakeTimers();
    const memory = host();
    const { store, held } = heldStore(memory.workbooks);
    const options = {
      workbookId: 'book',
      drafts: memory.drafts,
      autosaveDelay: Infinity,
      draftDelay: 5,
    };
    const session = createWorkbookSession({ ...options, workbooks: store });
    await session.ready;
    change(session, 'first');
    const saving = session.save();
    change(session, 'second');
    await vi.advanceTimersByTimeAsync(5);
    expect(await memory.drafts.get('book')).toMatchObject({ value: { baseRevision: 'r1' } });
    await held[0].answer();
    await saving;
    session.close();
    const next = createWorkbookSession({ ...options, workbooks: memory.workbooks });
    await next.ready;
    expect(next.draft()).toMatchObject({ baseRevision: 'r2', stale: false });
    expect(next.restoreDraft()).toBe(true);
    await next.save();
    expect(await memory.workbooks.load('book')).toMatchObject({
      value: { content: createWorkbook([['second']]) },
    });
    next.close();
  });

  it('accepts receipts only for real editor transaction IDs after draft restoration', async () => {
    const memory = host();
    await memory.drafts.put('book', {
      content: createWorkbook([['recovered']]),
      baseRevision: 'r1',
      savedAt: 'now',
    });
    const session = createWorkbookSession({
      ...memory,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    expect(session.restoreDraft()).toBe(true);
    session.acknowledge('draft:1');
    expect(session.status().dirty).toBe(true);
    change(session, 'new edit', 'draft:1');
    session.acknowledge('draft:1');
    expect(session.status().dirty).toBe(false);
    session.close();
  });

  it('keeps the active recovery draft when dismissing a previous visit’s offer', async () => {
    vi.useFakeTimers();
    const memory = host();
    await memory.drafts.put('book', {
      content: createWorkbook([['previous']]),
      baseRevision: 'r1',
      savedAt: 'earlier',
    });
    const session = createWorkbookSession({
      ...memory,
      workbookId: 'book',
      autosaveDelay: Infinity,
      draftDelay: 1,
    });
    await session.ready;
    change(session, 'new edit');
    await vi.advanceTimersByTimeAsync(1);
    session.discardDraft();
    await vi.advanceTimersByTimeAsync(0);
    expect(await memory.drafts.get('book')).toMatchObject({
      value: { content: createWorkbook([['new edit']]) },
    });
    expect(session.draft()).toBeNull();
    session.close();
  });

  it('prevents a closed session from clearing recovery data for its successor', async () => {
    const memory = host();
    await memory.drafts.put('book', {
      content: createWorkbook([['old']]),
      baseRevision: 'r1',
      savedAt: 'earlier',
    });
    const session = createWorkbookSession({
      ...memory,
      workbookId: 'book',
      autosaveDelay: Infinity,
    });
    await session.ready;
    change(session, 'old edit', 'old-id');
    session.close();
    const fresh = {
      content: createWorkbook([['new session']]),
      baseRevision: 'r1',
      savedAt: 'later',
    };
    await memory.drafts.put('book', fresh);
    session.acknowledge('old-id');
    session.discardDraft();
    await Promise.resolve();
    expect(await memory.drafts.get('book')).toEqual({ ok: true, value: fresh });
  });

  it('does not enqueue a draft after a change subscriber closes the session', async () => {
    vi.useFakeTimers();
    const memory = host();
    const session = createWorkbookSession({
      ...memory,
      workbookId: 'book',
      autosaveDelay: Infinity,
      draftDelay: 1,
    });
    await session.ready;
    session.subscribe(() => {
      if (session.status().dirty) session.close();
    });
    change(session, 'old session');
    const fresh = {
      content: createWorkbook([['new session']]),
      baseRevision: 'r1',
      savedAt: 'later',
    };
    await memory.drafts.put('book', fresh);
    await vi.advanceTimersByTimeAsync(5);
    expect(await memory.drafts.get('book')).toEqual({ ok: true, value: fresh });
  });

  it('keeps the recovery draft after an immediate failed flush and uses the actual edit base', async () => {
    vi.useFakeTimers();
    const memory = host();
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      drafts: memory.drafts,
      workbookId: 'book',
      autosaveDelay: Infinity,
      draftDelay: 5,
    });
    await session.ready;
    change(session, 'unsaved');
    memory.memory.failNext('save', { kind: 'unavailable', message: 'Offline' });
    await expect(session.flush()).rejects.toThrow('Offline');
    await vi.advanceTimersByTimeAsync(5);
    expect(await memory.drafts.get('book')).toMatchObject({
      ok: true,
      value: { baseRevision: 'r1', content: createWorkbook([['unsaved']]) },
    });
    await memory.workbooks.save('book', {
      content: createWorkbook([['remote']]),
      baseRevision: 'r1',
    });
    await expect(session.save()).rejects.toThrow('changed');
    change(session, 'newer');
    await vi.advanceTimersByTimeAsync(5);
    expect(await memory.drafts.get('book')).toMatchObject({
      ok: true,
      value: { baseRevision: 'r1', content: createWorkbook([['newer']]) },
    });
    session.close();
  });

  it('orders clearing behind a pending draft write', async () => {
    vi.useFakeTimers();
    const memory = host();
    let finish!: () => void;
    const waiting = new Promise<void>((resolve) => {
      finish = resolve;
    });
    const put = vi.fn(async (...args: Parameters<typeof memory.drafts.put>) => {
      await waiting;
      return memory.drafts.put(...args);
    });
    const clear = vi.fn(memory.drafts.clear);
    const session = createWorkbookSession({
      workbooks: memory.workbooks,
      drafts: { ...memory.drafts, put, clear },
      workbookId: 'book',
      autosaveDelay: Infinity,
      draftDelay: 5,
    });
    await session.ready;
    change(session, 'unsaved');
    await vi.advanceTimersByTimeAsync(5);
    expect(put).toHaveBeenCalledOnce();
    await session.flush();
    expect(clear).not.toHaveBeenCalled();
    finish();
    await vi.advanceTimersByTimeAsync(0);
    expect(await memory.drafts.get('book')).toEqual({ ok: true, value: null });
    session.close();
  });

  it('orders recovery across sessions sharing the same adapter and workbook', async () => {
    vi.useFakeTimers();
    const memory = createMemoryHost({
      workbooks: { book: createWorkbook(), other: createWorkbook() },
    });
    let release = () => {};
    const blocked = new Promise<void>((resolve) => {
      release = resolve;
    });
    const put = vi.fn<typeof memory.drafts.put>(async (id, draft) => {
      const result = await memory.drafts.put(id, draft);
      await blocked;
      return result;
    });
    const drafts = { ...memory.drafts, put };
    const options = {
      workbooks: memory.workbooks,
      drafts,
      workbookId: 'book',
      autosaveDelay: Infinity,
      draftDelay: 1,
    };
    const first = createWorkbookSession(options);
    await first.ready;
    change(first, 'old', 'first');
    await vi.advanceTimersByTimeAsync(1);
    expect(put).toHaveBeenCalledTimes(1);
    await first.save();
    first.close();
    const second = createWorkbookSession(options);
    const unrelated = createWorkbookSession({ ...options, workbookId: 'other' });
    expect(await unrelated.ready).toBe(true);
    unrelated.close();
    release();
    expect(await second.ready).toBe(true);
    expect(second.draft()).toBeNull();
    change(second, 'new recovery data', 'second');
    await vi.advanceTimersByTimeAsync(1);
    expect(await drafts.get('book')).toMatchObject({
      value: { content: createWorkbook([['new recovery data']]) },
    });
    second.close();
  });

  it('keeps unsaved content, offers it to the next session and clears it once saved', async () => {
    vi.useFakeTimers();
    const memory = host();
    const options = {
      workbooks: memory.workbooks,
      drafts: memory.drafts,
      workbookId: 'book',
      autosaveDelay: Infinity,
      draftDelay: 5,
      now: () => '2026-11-15T12:00:00Z',
    };
    const first = createWorkbookSession(options);
    await first.ready;
    change(first, 'unsaved');
    await vi.advanceTimersByTimeAsync(5);
    first.close();
    const second = createWorkbookSession(options);
    await second.ready;
    expect(second.draft()).toEqual({
      savedAt: '2026-11-15T12:00:00Z',
      baseRevision: 'r1',
      stale: false,
    });
    expect(second.workbook()?.worksheets[0].data).toEqual([['0']]);
    expect(second.restoreDraft()).toBe(true);
    expect(second.workbook()?.worksheets[0].data).toEqual([['unsaved']]);
    expect(second.status().dirty).toBe(true);
    await second.save();
    expect((await memory.drafts.get('book')).ok).toBe(true);
    expect(await memory.drafts.get('book')).toEqual({ ok: true, value: null });
  });
});
