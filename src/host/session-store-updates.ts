import type { SavedState, StoredWorkbook, WorkbookStoreAdapter } from './adapters.js';
import { readStored } from './session-requests.js';

interface WatchedStore {
  workbooks: WorkbookStoreAdapter;
  workbookId: string;
  signal: AbortSignal;
}

/** Remember newer saves even when an opening load or unsaved edit temporarily prevents adoption. */
export function watchStoredWorkbook(
  { workbooks, workbookId, signal }: WatchedStore,
  current: () => SavedState | null,
  adopt: (workbook: StoredWorkbook) => void,
) {
  let announced: SavedState | undefined;
  let loading: Promise<void> | undefined;
  function remember(state: SavedState) {
    if (!announced || state.sequence > announced.sequence)
      announced = { revision: state.revision, sequence: state.sequence };
  }
  async function read() {
    const result = await readStored({ workbooks, workbookId }, signal);
    if (result.ok) remember(result.value);
    return result;
  }
  function needsLoad() {
    const stored = current();
    return (
      stored &&
      announced &&
      announced.sequence > stored.sequence &&
      announced.revision !== stored.revision
    );
  }
  async function catchUp() {
    let attempted: SavedState | undefined;
    try {
      while (needsLoad()) {
        const requested = announced;
        const result = await read();
        const latest = current();
        if (latest && result.ok && result.value.sequence > latest.sequence) adopt(result.value);
        // A notification may reach a replica before its content does. Allow one catch-up read per revision.
        if (announced === requested && (!result.ok || attempted === requested)) break;
        attempted = requested;
      }
    } finally {
      loading = undefined;
    }
  }
  function refresh() {
    if (loading || !needsLoad()) return loading;
    loading = Promise.resolve().then(catchUp);
    return loading;
  }
  let stop: (() => void) | undefined;
  function start() {
    if (stop || !workbooks.subscribe) return;
    let active = true;
    const unsubscribe = workbooks.subscribe(workbookId, (state) => {
      if (!active) return;
      remember(state);
      void refresh();
    });
    stop = () => {
      active = false;
      unsubscribe();
    };
  }
  start();
  return {
    read,
    refresh,
    start,
    remember,
    isOlder(state: SavedState, stored: SavedState | null) {
      return (
        state.sequence < Math.max(stored?.sequence ?? -Infinity, announced?.sequence ?? -Infinity)
      );
    },
    stop() {
      stop?.();
      stop = undefined;
    },
  };
}
