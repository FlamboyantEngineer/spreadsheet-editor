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
    try {
      while (needsLoad()) {
        const requested = announced;
        const result = await readStored({ workbooks, workbookId }, signal);
        const latest = current();
        if (latest && result.ok && result.value.sequence > latest.sequence) adopt(result.value);
        if (announced === requested) break;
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
  let stop = workbooks.subscribe?.(workbookId, (state) => {
    if (!announced || state.sequence > announced.sequence) announced = state;
    void refresh();
  });
  return {
    refresh,
    stop() {
      stop?.();
      stop = undefined;
    },
  };
}
