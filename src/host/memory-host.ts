import type { Workbook } from '../model/workbook.js';
import type {
  DraftsAdapter,
  EditorPerson,
  HostError,
  HostResult,
  IdentityAdapter,
  LifecycleAdapter,
  LifecycleEvent,
  PermissionsAdapter,
  SavedState,
  SpreadsheetHost,
  VersionStoreAdapter,
  WorkbookDraft,
  WorkbookStoreAdapter,
} from './adapters.js';
import { type EditorCapabilities, FULL_CAPABILITIES } from './capabilities.js';
import { createMemoryPresenceRoom, type MemoryPresenceRoom } from './memory-presence.js';
import {
  createMemoryStore,
  type MemoryRequest,
  type MemoryStore,
  notFound,
  stateOf,
  versionOf,
} from './memory-store.js';
import { notifyRegistered, subscribe } from './subscriptions.js';

export type { MemoryRequest } from './memory-store.js';

export interface MemoryHostOptions {
  /** The reader; Reader, with id `reader`, by default. */
  reader?: EditorPerson | undefined;
  /** Other people the identity adapter knows. */
  people?: readonly EditorPerson[] | undefined;
  /** What the reader may do with every workbook; everything by default. */
  capabilities?: EditorCapabilities | undefined;
  /** The stored workbooks, by id, each at its first saved state. */
  workbooks?: Readonly<Record<string, Workbook>> | undefined;
  /** The time saves and versions are recorded at. */
  now?: (() => string) | undefined;
  /** A presence room shared with other memory hosts; a room of its own by default. */
  presence?: MemoryPresenceRoom | undefined;
}

/** Controls for labs and tests. */
export interface MemoryHostControls {
  /** Fails the next request of a kind with this error. */
  failNext(request: MemoryRequest, error: HostError): void;
  /** Gives the reader other capabilities and tells the subscribers. */
  setCapabilities(capabilities: EditorCapabilities): void;
  /** Tells the lifecycle subscribers of a lifecycle change. */
  emitLifecycle(event: LifecycleEvent): void;
}

export interface MemoryHost extends SpreadsheetHost {
  identity: IdentityAdapter;
  permissions: PermissionsAdapter;
  workbooks: WorkbookStoreAdapter;
  versions: VersionStoreAdapter;
  drafts: DraftsAdapter;
  lifecycle: LifecycleAdapter;
  memory: MemoryHostControls;
}

function identityAdapter(
  reader: EditorPerson,
  directory: readonly EditorPerson[],
): IdentityAdapter {
  const people = [
    reader,
    ...directory.filter((person) => person.id !== reader.id).map((person) => ({ ...person })),
  ];
  const byId = new Map<string, EditorPerson>();
  for (const person of people) if (!byId.has(person.id)) byId.set(person.id, person);
  return {
    currentPerson: () => ({ ...reader }),
    async findPeople(query) {
      const needle = query.trim().toLowerCase();
      return people
        .filter((person) => person.name.toLowerCase().includes(needle))
        .map((person) => ({ ...person }));
    },
    async resolvePeople(ids) {
      return ids.flatMap((id) => {
        const person = byId.get(id);
        return person ? [{ ...person }] : [];
      });
    },
  };
}

function workbookAdapter(store: MemoryStore): WorkbookStoreAdapter {
  return {
    async load(id) {
      const failure = store.failed('load');
      if (failure) return failure;
      const entry = store.existing(id);
      return entry ? { ok: true, value: store.stored(id, entry) } : notFound(`workbook ${id}`);
    },
    async save(id, save): Promise<HostResult<SavedState>> {
      const failure = store.failed('save');
      if (failure) return failure;
      const entry = store.existing(id);
      if (!entry) return notFound(`workbook ${id}`);
      if (save.baseRevision === store.latest(entry).revision) {
        const prepared = store.prepare(save.content);
        // The host clock can save synchronously. Check the base again before the atomic append.
        if (save.baseRevision === store.latest(entry).revision)
          return { ok: true, value: stateOf(store.saveNew(entry, prepared, null)) };
      }
      return {
        ok: false,
        error: {
          kind: 'conflict',
          message: 'The workbook changed.',
          current: store.stored(id, entry),
        },
      };
    },
    subscribe(id, onSaved) {
      const entry = store.entryOf(id);
      return subscribe(entry.saved, onSaved);
    },
  };
}

function versionAdapter(store: MemoryStore): VersionStoreAdapter {
  const versionIn = (id: string, revision: string) => {
    const entry = store.existing(id);
    const version = entry?.versions.get(revision);
    return entry && version ? { entry, version } : undefined;
  };
  return {
    async list(id) {
      const failure = store.failed('versions');
      if (failure) return failure;
      const entry = store.existing(id);
      return entry
        ? { ok: true, value: Array.from(entry.versions.values(), versionOf).reverse() }
        : notFound(`workbook ${id}`);
    },
    async load(id, revision) {
      const failure = store.failed('versions');
      if (failure) return failure;
      const version = store.existing(id)?.versions.get(revision);
      return version
        ? { ok: true, value: structuredClone(version.content) }
        : notFound(`version ${revision}`);
    },
    async create(id, { content, label }) {
      const failure = store.failed('versions');
      if (failure) return failure;
      const entry = store.existing(id);
      if (!entry) return notFound(`workbook ${id}`);
      return { ok: true, value: versionOf(store.saveNew(entry, store.prepare(content), label)) };
    },
    async rename(id, revision, label) {
      const failure = store.failed('versions');
      if (failure) return failure;
      const found = versionIn(id, revision);
      if (!found) return notFound(`version ${revision}`);
      found.version.label = label;
      notifyRegistered(found.entry.changed, (onChange) => onChange());
      return { ok: true, value: versionOf(found.version) };
    },
    async restore(id, revision) {
      const failure = store.failed('versions');
      if (failure) return failure;
      const found = versionIn(id, revision);
      if (!found) return notFound(`version ${revision}`);
      return {
        ok: true,
        value: stateOf(store.saveNew(found.entry, store.prepare(found.version.content), null)),
      };
    },
    subscribe(id, onChange) {
      const entry = store.entryOf(id);
      return subscribe(entry.changed, onChange);
    },
  };
}

function draftsAdapter(store: MemoryStore): DraftsAdapter {
  const drafts = new Map<string, WorkbookDraft>();
  return {
    async get(id) {
      const failure = store.failed('drafts');
      if (failure) return failure;
      const draft = drafts.get(id);
      return { ok: true, value: draft ? structuredClone(draft) : null };
    },
    async put(id, draft) {
      const failure = store.failed('drafts');
      if (failure) return failure;
      drafts.set(id, structuredClone(draft));
      return { ok: true, value: null };
    },
    async clear(id) {
      const failure = store.failed('drafts');
      if (failure) return failure;
      drafts.delete(id);
      return { ok: true, value: null };
    },
  };
}

/** A complete host kept in memory, for labs, tests and standalone pages (SE-ADAPTERS-3). */
export function createMemoryHost(options: MemoryHostOptions = {}): MemoryHost {
  const reader = { ...(options.reader ?? { id: 'reader', name: 'Reader' }) };
  const now = options.now ?? (() => new Date().toISOString());
  let capabilities = { ...(options.capabilities ?? FULL_CAPABILITIES) };
  const capabilityListeners = new Set<(capabilities: EditorCapabilities) => void>();
  const lifecycleListeners = new Set<(event: LifecycleEvent) => void>();
  const store = createMemoryStore({ workbooks: options.workbooks ?? {}, now }, reader.id);
  const presence = (options.presence ?? createMemoryPresenceRoom()).join(reader);
  return {
    identity: identityAdapter(reader, options.people ?? []),
    permissions: {
      capabilities: async () => ({ ...capabilities }),
      subscribe(_workbookId, onCapabilities) {
        return subscribe(capabilityListeners, onCapabilities);
      },
    },
    workbooks: workbookAdapter(store),
    versions: versionAdapter(store),
    presence,
    drafts: draftsAdapter(store),
    lifecycle: {
      subscribe(onEvent) {
        return subscribe(lifecycleListeners, onEvent);
      },
    },
    memory: {
      failNext(request, error) {
        store.failures.set(request, [
          ...(store.failures.get(request) ?? []),
          structuredClone(error),
        ]);
      },
      setCapabilities(next) {
        capabilities = { ...next };
        notifyRegistered(capabilityListeners, (onCapabilities) =>
          onCapabilities({ ...capabilities }),
        );
      },
      emitLifecycle(event) {
        notifyRegistered(lifecycleListeners, (onEvent) => onEvent(event));
      },
    },
  };
}
