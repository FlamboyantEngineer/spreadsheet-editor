import type { SavedState, StoredWorkbook, WorkbookStoreAdapter } from './adapters.js';
import { answer } from './session-requests.js';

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
  async function refresh() {
    const stored = current();
    if (
      !stored ||
      !announced ||
      announced.sequence <= stored.sequence ||
      announced.revision === stored.revision
    )
      return;
    const result = await answer(() => workbooks.load(workbookId, signal));
    const latest = current();
    if (latest && result.ok && result.value.sequence > latest.sequence) adopt(result.value);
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
