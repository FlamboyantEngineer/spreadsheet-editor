import { copyWorkbook } from '../model/workbook.js';
import type { DraftsAdapter, WorkbookDraft } from './adapters.js';
import { answer, DEFAULT_DRAFT_DELAY, type Timer } from './session-requests.js';
import type { WorkbookDraftOffer, WorkbookSessionOptions } from './workbook-session.js';

// Only sessions explicitly given the same adapter and workbook share outstanding draft I/O.
const pendingWrites = new WeakMap<DraftsAdapter, Map<string, Promise<void>>>();

function queueWrite(adapter: DraftsAdapter, workbookId: string, draft: WorkbookDraft | null) {
  const pending = pendingWrites.get(adapter) ?? new Map<string, Promise<void>>();
  pendingWrites.set(adapter, pending);
  const prior = pending.get(workbookId) ?? Promise.resolve();
  const write = prior
    .then(async () => {
      if (draft) await adapter.put(workbookId, draft);
      else await adapter.clear(workbookId);
    })
    .catch(() => {});
  pending.set(workbookId, write);
  void write.then(() => {
    if (pending.get(workbookId) === write) pending.delete(workbookId);
  });
}

/** Describe the recovery offer without exposing its stored content to subscribers. */
export function describeDraft(
  draft: WorkbookDraft | null,
  revision: string | undefined,
): WorkbookDraftOffer | null {
  return (
    draft && {
      baseRevision: draft.baseRevision,
      savedAt: draft.savedAt,
      stale: draft.baseRevision !== revision,
    }
  );
}

/** Order writes so a late put cannot outlive a newer clear or put. */
export function createSessionDrafts({
  drafts: adapter,
  workbookId,
  draftDelay = DEFAULT_DRAFT_DELAY,
  now = () => new Date().toISOString(),
}: WorkbookSessionOptions) {
  let timer: Timer | null = null;
  function stop() {
    if (timer) clearTimeout(timer);
    timer = null;
  }
  function write(draft: Omit<WorkbookDraft, 'savedAt'> | null) {
    stop();
    if (adapter && draft)
      queueWrite(adapter, workbookId, {
        ...draft,
        content: copyWorkbook(draft.content),
        savedAt: now(),
      });
  }
  return {
    stop,
    write,
    schedule(read: () => Omit<WorkbookDraft, 'savedAt'> | null) {
      if (!adapter) return;
      stop();
      timer = setTimeout(() => write(read()), draftDelay);
    },
    clear() {
      stop();
      if (adapter) queueWrite(adapter, workbookId, null);
    },
    async read() {
      if (!adapter) return null;
      await pendingWrites.get(adapter)?.get(workbookId);
      const result = await answer(() => adapter.get(workbookId));
      return result.ok ? result.value : null;
    },
  };
}
