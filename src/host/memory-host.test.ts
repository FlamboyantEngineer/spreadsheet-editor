import { describe, expect, it, vi } from 'vitest';
import { requireDefined } from '../model/require-defined.js';
import { createWorkbook } from '../model/workbook.js';
import type { SpreadsheetHost } from './adapters.js';
import { READ_ONLY_CAPABILITIES } from './capabilities.js';
import { createMemoryHost } from './memory-host.js';
import { createMemoryPresenceRoom } from './memory-presence.js';
import type { SpreadsheetPeer } from './presence-adapters.js';

const at = '2026-11-15T12:00:00.000Z';

describe('SE-ADAPTERS-1: host contract', () => {
  it.each(['save', 'create'] as const)(
    'SE-ADAPTERS-1.3: preserves a nested save when the host clock runs during %s',
    async (method) => {
      // The clock runs once more for the nested save itself; only the first reading nests a save.
      let onTime: (() => void) | undefined;
      const memory = createMemoryHost({
        workbooks: { book: createWorkbook() },
        now: () => {
          onTime?.();
          return at;
        },
      });
      const nestedContent = createWorkbook([['inner']]);
      let nested: ReturnType<typeof memory.workbooks.save> | undefined;
      onTime = () => {
        onTime = undefined;
        nested = memory.workbooks.save('book', { baseRevision: 'r1', content: nestedContent });
      };
      const content = createWorkbook([['outer']]);
      const outer =
        method === 'save'
          ? await memory.workbooks.save('book', { content, baseRevision: 'r1' })
          : await requireDefined(memory.versions.create)('book', { content, label: 'outer' });
      expect(await nested).toMatchObject({ ok: true, value: { revision: 'r2' } });
      expect(outer).toMatchObject(
        method === 'save'
          ? { ok: false, error: { kind: 'conflict', current: { revision: 'r2' } } }
          : { ok: true, value: { revision: 'r3' } },
      );
      expect(await memory.versions.load('book', 'r2')).toEqual({ ok: true, value: nestedContent });
    },
  );

  it('SE-ADAPTERS-1.3: unsubscribing one registration keeps a second use of the same callback', async () => {
    const memory = createMemoryHost({ workbooks: { book: createWorkbook() } });
    const saved = vi.fn();
    const subscribe = requireDefined(memory.workbooks.subscribe);
    const first = subscribe('book', saved);
    const second = subscribe('book', saved);
    first();
    await memory.workbooks.save('book', { baseRevision: 'r1', content: createWorkbook() });
    second();
    expect(saved).toHaveBeenCalledExactlyOnceWith({ revision: 'r2', sequence: 2 });
  });

  it('SE-ADAPTERS-4.2: a peer subscribing during a publication receives one initial snapshot', () => {
    const room = createMemoryPresenceRoom();
    const observer = room.join({ id: 'observer', name: 'Observer' });
    const later = vi.fn();
    observer.subscribe('book', (peers) => {
      if (peers.length) observer.subscribe('book', later);
    });
    room.join({ id: 'author', name: 'Author' }).publish('book', { status: 'active', at: null });
    expect(later).toHaveBeenCalledTimes(1);
  });

  it('SE-ADAPTERS-4.2: a peer observer failure cannot hide an edit lock from later observers', () => {
    const room = createMemoryPresenceRoom();
    const reader = room.join({ id: 'reader', name: 'Reader' });
    const editor = room.join({ id: 'editor', name: 'Editor' });
    const failure = new Error('observer failed');
    reader.subscribe('book', (peers) => {
      if (peers.length) throw failure;
    });
    const healthy = vi.fn();
    reader.subscribe('book', healthy);
    const editLock = { sheetId: 's', range: 'A1' };
    expect(() => editor.publish('book', { status: 'active', at: editLock, editLock })).toThrow(
      failure,
    );
    expect(healthy).toHaveBeenLastCalledWith([expect.objectContaining({ editLock })]);
  });

  it('SE-ADAPTERS-4.2: a failing initial presence subscription does not leave a listener behind', () => {
    const room = createMemoryPresenceRoom();
    const reader = room.join({ id: 'reader', name: 'Reader' });
    const broken = vi.fn(() => {
      throw new Error('closed panel');
    });
    expect(() => reader.subscribe('book', broken)).toThrow('closed panel');
    const editor = room.join({ id: 'editor', name: 'Editor' });
    expect(() => editor.publish('book', { status: 'active', at: null })).not.toThrow();
    expect(broken).toHaveBeenCalledOnce();
  });

  it('SE-ADAPTERS-1.1: a host needs only identity and permissions', () => {
    const memory = createMemoryHost();
    const host: SpreadsheetHost = { identity: memory.identity, permissions: memory.permissions };
    expect(host.workbooks).toBeUndefined();
  });

  it('SE-ADAPTERS-1.2: expected failures resolve to results', async () => {
    const host = createMemoryHost();
    expect(await host.workbooks.load('missing')).toEqual({
      ok: false,
      error: { kind: 'not-found', message: 'No workbook missing.' },
    });
    host.memory.failNext('load', { kind: 'unavailable' });
    host.memory.failNext('load', { kind: 'denied' });
    expect(await host.workbooks.load('a')).toEqual({ ok: false, error: { kind: 'unavailable' } });
    expect(await host.workbooks.load('a')).toEqual({ ok: false, error: { kind: 'denied' } });
  });

  it('SE-ADAPTERS-3.2: keeps a detached conflict snapshot in its queued failures', async () => {
    const memory = createMemoryHost();
    const current = {
      id: 'book',
      revision: 'r1',
      sequence: 1,
      content: createWorkbook([['before']]),
    };
    memory.memory.failNext('load', { kind: 'conflict', current });
    current.content.worksheets[0].data[0][0] = 'after';
    const result = await memory.workbooks.load('book');
    expect(result).toMatchObject({
      ok: false,
      error: { current: { content: { worksheets: [{ data: [['before']] }] } } },
    });
  });
  it('SE-ADAPTERS-1.3: delivers saved revisions to each subscriber in order during reentrant saves', async () => {
    const book = createWorkbook([['first']]);
    const memory = createMemoryHost({ workbooks: { book } });
    const save = memory.workbooks.save;
    let nested: Promise<unknown> | undefined;
    const seen: number[] = [];
    requireDefined(memory.workbooks.subscribe)('book', (state) => {
      if (state.sequence === 2)
        nested = save('book', { baseRevision: state.revision, content: book });
    });
    requireDefined(memory.workbooks.subscribe)('book', (state) => seen.push(state.sequence));
    await save('book', { baseRevision: 'r1', content: book });
    await nested;
    expect(seen).toEqual([2, 3]);
  });
  it('SE-ADAPTERS-1.3: drains committed revisions to healthy listeners before propagating a subscriber failure', async () => {
    const book = createWorkbook([['first']]);
    const memory = createMemoryHost({ workbooks: { book } });
    const firstError = new Error('version observer failed');
    let nested: Promise<unknown> | undefined;
    const versions = vi.fn();
    const seen: number[] = [];
    requireDefined(memory.versions.subscribe)('book', () => {
      if (nested) return;
      nested = memory.workbooks.save('book', { baseRevision: 'r2', content: book });
      throw firstError;
    });
    requireDefined(memory.versions.subscribe)('book', versions);
    requireDefined(memory.workbooks.subscribe)('book', () => {
      throw new Error('save observer failed');
    });
    requireDefined(memory.workbooks.subscribe)('book', (state) => seen.push(state.sequence));
    await expect(memory.workbooks.save('book', { baseRevision: 'r1', content: book })).rejects.toBe(
      firstError,
    );
    await expect(nested).resolves.toMatchObject({ ok: true, value: { sequence: 3 } });
    expect(seen).toEqual([2, 3]);
    expect(versions).toHaveBeenCalledTimes(2);
  });
  it('SE-ADAPTERS-1.3: a save names its base revision and a stale one is a conflict with the stored workbook', async () => {
    const host = createMemoryHost({ workbooks: { a: createWorkbook([['1']]) }, now: () => at });
    const loaded = await host.workbooks.load('a');
    if (!loaded.ok) throw new Error('not loaded');
    expect(loaded.value).toMatchObject({ id: 'a', revision: 'r1', sequence: 1 });
    const saved: unknown[] = [];
    requireDefined(host.workbooks.subscribe)('a', (state) => saved.push(state));
    const first = await host.workbooks.save('a', {
      content: createWorkbook([['2']]),
      baseRevision: loaded.value.revision,
    });
    expect(first).toEqual({ ok: true, value: { revision: 'r2', sequence: 2 } });
    expect(saved).toEqual([{ revision: 'r2', sequence: 2 }]);
    const stale = await host.workbooks.save('a', {
      content: createWorkbook([['3']]),
      baseRevision: 'r1',
    });
    expect(stale.ok).toBe(false);
    if (stale.ok) return;
    expect(stale.error.kind).toBe('conflict');
    expect(stale.error.current?.revision).toBe('r2');
    expect(requireDefined(stale.error.current?.content.worksheets[0]).data).toEqual([['2']]);
  });
});

describe('SE-ADAPTERS-2: capabilities', () => {
  it('SE-ADAPTERS-2.2: the host follows changes to what the reader may do', async () => {
    const host = createMemoryHost();
    expect((await host.permissions.capabilities('a')).edit).toBe(true);
    const seen: boolean[] = [];
    const stop = requireDefined(host.permissions.subscribe)('a', (next) => seen.push(next.edit));
    host.memory.setCapabilities(READ_ONLY_CAPABILITIES);
    stop();
    host.memory.setCapabilities({ ...READ_ONLY_CAPABILITIES, edit: true });
    expect(seen).toEqual([false]);
    expect((await host.permissions.capabilities('a')).edit).toBe(true);
  });
});

describe('SE-ADAPTERS-3: in-memory host', () => {
  it('SE-ADAPTERS-3.1: defaults to a reader named Reader with every capability', async () => {
    const host = createMemoryHost();
    expect(host.identity.currentPerson()).toEqual({ id: 'reader', name: 'Reader' });
    expect(await host.permissions.capabilities('any')).toEqual({
      edit: true,
      suggest: true,
      comment: true,
      decide: true,
      saveVersion: true,
      history: true,
    });
  });

  it('SE-ADAPTERS-3.2: returns copies and shares nothing between hosts', async () => {
    const workbook = createWorkbook([['1']]);
    const host = createMemoryHost({ workbooks: { a: workbook } });
    requireDefined(requireDefined(workbook.worksheets[0]).data[0])[0] = 'changed';
    const loaded = await host.workbooks.load('a');
    if (!loaded.ok) throw new Error('not loaded');
    requireDefined(requireDefined(loaded.value.content.worksheets[0]).data[0])[0] = 'mutated';
    const again = await host.workbooks.load('a');
    expect(again.ok && requireDefined(again.value.content.worksheets[0]).data).toEqual([['1']]);
    expect((await createMemoryHost().workbooks.load('a')).ok).toBe(false);
  });

  it('SE-ADAPTERS-1.4 and SE-ADAPTERS-3.3: finds people by name and resolves known ids', async () => {
    const host = createMemoryHost({
      reader: { id: 'r', name: 'Robin' },
      people: [
        { id: 'm', name: 'Morgan' },
        { id: 'a', name: 'Alex' },
      ],
    });
    expect((await host.identity.findPeople('  MOR ')).map((person) => person.id)).toEqual(['m']);
    expect((await host.identity.findPeople('')).map((person) => person.id)).toEqual([
      'r',
      'm',
      'a',
    ]);
    expect(await host.identity.resolvePeople(['a', 'gone', 'r'])).toEqual([
      { id: 'a', name: 'Alex' },
      { id: 'r', name: 'Robin' },
    ]);
  });

  it('SE-ADAPTERS-3.2 and SE-ADAPTERS-3.3: retains its own directory and resolves duplicate IDs in request order', async () => {
    const original = { id: 'a', name: 'Alex' };
    const host = createMemoryHost({ people: [original, { id: 'a', name: 'Other' }] });
    original.name = 'Edited outside the host';
    original.id = 'other';
    const resolved = await host.identity.resolvePeople(['a', 'unknown', 'a']);
    expect(resolved).toEqual([
      { id: 'a', name: 'Alex' },
      { id: 'a', name: 'Alex' },
    ]);
    resolved[0].name = 'Edited by caller';
    expect(await host.identity.findPeople('alex')).toEqual([{ id: 'a', name: 'Alex' }]);
  });

  it('SE-ADAPTERS-1.5 and SE-ADAPTERS-3.4: keeps every saved state as a version, newest first, and restores one', async () => {
    const host = createMemoryHost({ workbooks: { a: createWorkbook([['1']]) }, now: () => at });
    await host.workbooks.save('a', { content: createWorkbook([['2']]), baseRevision: 'r1' });
    const changes: string[] = [];
    requireDefined(host.versions.subscribe)('a', () => changes.push('changed'));
    const named = await requireDefined(host.versions.create)('a', {
      content: createWorkbook([['3']]),
      label: 'Named',
    });
    expect(named).toEqual({
      ok: true,
      value: { revision: 'r3', sequence: 3, savedAt: at, author: 'reader', label: 'Named' },
    });
    await requireDefined(host.versions.rename)('a', 'r1', 'First');
    const list = await host.versions.list('a');
    expect(list.ok && list.value.map((version) => [version.revision, version.label])).toEqual([
      ['r3', 'Named'],
      ['r2', null],
      ['r1', 'First'],
    ]);
    const restored = await requireDefined(host.versions.restore)('a', 'r1');
    expect(restored).toEqual({ ok: true, value: { revision: 'r4', sequence: 4 } });
    const current = await host.workbooks.load('a');
    expect(current.ok && requireDefined(current.value.content.worksheets[0]).data).toEqual([['1']]);
    expect(await host.versions.load('a', 'r9')).toMatchObject({ ok: false });
    expect(changes).toEqual(['changed', 'changed', 'changed']);
  });

  it('SE-ADAPTERS-3.5: keeps one draft per workbook', async () => {
    const host = createMemoryHost();
    const draft = { content: createWorkbook([['x']]), baseRevision: 'r1', savedAt: at };
    expect(await host.drafts.get('a')).toEqual({ ok: true, value: null });
    await host.drafts.put('a', draft);
    requireDefined(requireDefined(draft.content.worksheets[0]).data[0])[0] = 'changed';
    const kept = await host.drafts.get('a');
    expect(kept.ok && requireDefined(kept.value?.content.worksheets[0]).data).toEqual([['x']]);
    await host.drafts.clear('a');
    expect(await host.drafts.get('a')).toEqual({ ok: true, value: null });
  });

  it('SE-ADAPTERS-3.6: consumes failures on the requested version and draft mutation', async () => {
    const host = createMemoryHost({ workbooks: { a: createWorkbook() } });
    const draft = { content: createWorkbook(), baseRevision: 'r1', savedAt: at };
    await host.drafts.put('a', draft);
    host.memory.failNext('drafts', { kind: 'unavailable' });
    expect(await host.drafts.clear('a')).toEqual({ ok: false, error: { kind: 'unavailable' } });
    expect(await host.drafts.get('a')).toEqual({ ok: true, value: draft });
    for (const request of [
      () => requireDefined(host.versions.create)('a', { content: createWorkbook(), label: 'New' }),
      () => requireDefined(host.versions.rename)('a', 'r1', 'Renamed'),
      () => requireDefined(host.versions.restore)('a', 'r1'),
    ]) {
      host.memory.failNext('versions', { kind: 'denied' });
      expect(await request()).toEqual({ ok: false, error: { kind: 'denied' } });
    }
    const list = await host.versions.list('a');
    expect(list.ok && list.value.map(({ revision, label }) => [revision, label])).toEqual([
      ['r1', null],
    ]);
  });
  it('SE-ADAPTERS-3.6: tells lifecycle subscribers of a change', () => {
    const host = createMemoryHost();
    const events: string[] = [];
    const stop = host.lifecycle.subscribe((event) => events.push(event));
    host.memory.emitLifecycle('hidden');
    stop();
    host.memory.emitLifecycle('visible');
    expect(events).toEqual(['hidden']);
  });
});

describe('SE-ADAPTERS-4: presence', () => {
  it('SE-ADAPTERS-4.2: withdrawing from an older editor retains the newer publication for the same person', () => {
    const room = createMemoryPresenceRoom();
    const original = room.join({ id: 'pat', name: 'Pat' }),
      later = room.join({ id: 'pat', name: 'Pat' }),
      seen = vi.fn();
    room.join({ id: 'kim', name: 'Kim' }).subscribe('book', seen);
    original.publish('book', { at: null, status: 'idle' });
    later.publish('book', {
      at: { sheetId: 's', range: 'B2' },
      editLock: { sheetId: 's', range: 'B2' },
      status: 'active',
    });
    original.publish('book', null);
    expect(seen).toHaveBeenLastCalledWith([
      expect.objectContaining({ id: 'pat', editLock: { sheetId: 's', range: 'B2' } }),
    ]);
    later.publish('book', null);
    expect(seen).toHaveBeenLastCalledWith([]);
  });
  it('SE-ADAPTERS-4.1: sharing another peer’s place retains the local joined identity', () => {
    const room = createMemoryPresenceRoom(),
      seen = vi.fn();
    const pat = room.join({ id: 'pat', name: 'Pat' });
    room.join({ id: 'kim', name: 'Kim' }).subscribe('book', seen);
    const place: SpreadsheetPeer = {
      id: 'alex',
      name: 'Alex',
      avatar: 'alex.png',
      at: { sheetId: 's', range: 'A1' },
      status: 'active',
    };
    pat.publish('book', place);
    expect(seen).toHaveBeenLastCalledWith([
      { id: 'pat', name: 'Pat', at: place.at, status: 'active' },
    ]);
  });
  it('SE-ADAPTERS-4.2: snapshots a joined identity for publishing and withdrawing', () => {
    const room = createMemoryPresenceRoom(),
      person = { id: 'p', name: 'Pat' };
    const publisher = room.join(person),
      seen = vi.fn();
    room.join({ id: 'q', name: 'Quinn' }).subscribe('book', seen);
    publisher.publish('book', { at: null, status: 'active' });
    person.id = 'another';
    person.name = 'Changed';
    publisher.publish('book', { at: null, status: 'idle' });
    expect(seen).toHaveBeenLastCalledWith([{ id: 'p', name: 'Pat', at: null, status: 'idle' }]);
    publisher.publish('book', null);
    expect(seen).toHaveBeenLastCalledWith([]);
  });
  it('SE-ADAPTERS-4.2: one subscriber cannot alter the next subscriber’s copy of a peer', () => {
    const room = createMemoryPresenceRoom();
    const publisher = room.join({ id: 'p', name: 'Pat' });
    publisher.publish('book', { at: { sheetId: 's', range: 'A1' }, status: 'active' });
    const reader = room.join({ id: 'r', name: 'Reader' });
    reader.subscribe('book', ([peer]) => {
      if (peer.at) Object.assign(peer.at, { range: 'B2' });
    })();
    const seen = vi.fn();
    reader.subscribe('book', seen)();
    expect(seen).toHaveBeenCalledWith([
      expect.objectContaining({ at: { sheetId: 's', range: 'A1' } }),
    ]);
  });
  it('SE-ADAPTERS-4.1 and SE-ADAPTERS-4.2: people in one room see each other, not themselves, by name', () => {
    const room = createMemoryPresenceRoom();
    const robin = createMemoryHost({ reader: { id: 'r', name: 'Robin' }, presence: room });
    const alex = createMemoryHost({
      reader: { id: 'a', name: 'Alex', avatarUrl: 'https://example.com/a.png' },
      presence: room,
    });
    const seen: (readonly SpreadsheetPeer[])[] = [];
    const stop = requireDefined(robin.presence).subscribe('book', (peers) => seen.push(peers));
    requireDefined(robin.presence).publish('book', {
      at: { sheetId: 's', range: 'A1' },
      status: 'active',
    });
    requireDefined(alex.presence).publish('book', {
      at: { sheetId: 's', range: 'B2:C3' },
      editLock: { sheetId: 's', range: 'B2' },
      status: 'idle',
    });
    requireDefined(alex.presence).publish('other', { at: null, status: 'active' });
    requireDefined(alex.presence).publish('book', null);
    stop();
    expect(seen).toEqual([
      [],
      [],
      [
        {
          id: 'a',
          name: 'Alex',
          avatar: 'https://example.com/a.png',
          at: { sheetId: 's', range: 'B2:C3' },
          editLock: { sheetId: 's', range: 'B2' },
          status: 'idle',
        },
      ],
      [],
    ]);
  });
});
