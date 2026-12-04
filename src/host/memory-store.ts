import { requireDefined } from '../model/require-defined.js';
import { assertWorkbook, type Workbook } from '../model/workbook.js';
import type {
  HostError,
  HostResult,
  SavedState,
  StoredWorkbook,
  WorkbookVersion,
} from './adapters.js';
import { notifyRegistered } from './subscriptions.js';

/** Requests the memory controls can make fail. */
export type MemoryRequest = 'load' | 'save' | 'versions' | 'drafts';

interface Entry {
  versions: Map<string, WorkbookVersion & { content: Workbook }>;
  /** The newest recorded version, kept explicitly rather than derived from revision names. */
  newest?: WorkbookVersion & { content: Workbook };
  saved: Set<(state: SavedState) => void>;
  notifications: SavedState[];
  changed: Set<() => void>;
}

export const notFound = (what: string): HostResult<never> => ({
  ok: false,
  error: { kind: 'not-found', message: `No ${what}.` },
});

function copy(workbook: Workbook): Workbook {
  const next = structuredClone(workbook);
  assertWorkbook(next);
  return next;
}

export const stateOf = ({ revision, sequence }: SavedState): SavedState => ({ revision, sequence });
export const versionOf = (version: WorkbookVersion): WorkbookVersion => ({
  revision: version.revision,
  sequence: version.sequence,
  savedAt: version.savedAt,
  author: version.author,
  label: version.label,
});

/** Deliver committed revisions in order before a failing observer returns control to the caller. */
function drainNotifications(entry: Entry): void {
  let failure: { error: unknown } | undefined;
  const notify = (observer: () => void) => {
    try {
      observer();
    } catch (error) {
      failure ??= { error };
    }
  };
  // A nested save appends to the queue while the current revision is still being delivered.
  for (const state of entry.notifications) {
    notify(() => notifyRegistered(entry.changed, (onChange) => onChange()));
    notify(() => notifyRegistered(entry.saved, (onSaved) => onSaved(stateOf(state))));
  }
  entry.notifications.length = 0;
  if (failure) throw failure.error;
}

/** The stored workbooks, their versions and listeners, and the failures queued for requests. */
export function createMemoryStore(
  { workbooks, now }: { workbooks: Readonly<Record<string, Workbook>>; now: () => string },
  author: string,
) {
  const failures = new Map<MemoryRequest, HostError[]>();
  const entries = new Map<string, Entry>();
  const latest = (entry: Entry) => requireDefined(entry.newest);
  const prepare = (content: Workbook) => ({ savedAt: now(), content: copy(content) });
  const record = (entry: Entry, prepared: ReturnType<typeof prepare>, label: string | null) => {
    const sequence = (entry.newest?.sequence ?? 0) + 1;
    const version = {
      revision: `r${sequence}`,
      sequence,
      ...prepared,
      author,
      label,
    };
    entry.versions.set(version.revision, version);
    entry.newest = version;
    return version;
  };
  const entryOf = (id: string) => {
    let entry = entries.get(id);
    if (!entry) {
      entry = { versions: new Map(), saved: new Set(), changed: new Set(), notifications: [] };
      entries.set(id, entry);
    }
    return entry;
  };
  for (const [id, workbook] of Object.entries(workbooks))
    record(entryOf(id), prepare(workbook), null);
  return {
    failures,
    latest,
    prepare,
    entryOf,
    stored: (id: string, entry: Entry): StoredWorkbook => ({
      id,
      ...stateOf(latest(entry)),
      content: structuredClone(latest(entry).content),
    }),
    saveNew(entry: Entry, prepared: ReturnType<typeof prepare>, label: string | null) {
      const version = record(entry, prepared, label);
      entry.notifications.push(stateOf(version));
      if (entry.notifications.length === 1) drainNotifications(entry);
      return version;
    },
    failed(request: MemoryRequest): { ok: false; error: HostError } | null {
      const error = failures.get(request)?.shift();
      return error ? { ok: false, error: { ...error } } : null;
    },
    existing(id: string) {
      const entry = entries.get(id);
      return entry?.versions.size ? entry : undefined;
    },
  };
}
export type MemoryStore = ReturnType<typeof createMemoryStore>;
