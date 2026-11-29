import { copyWorkbook } from '../model/workbook.js';
import type { DraftsAdapter, WorkbookDraft } from './adapters.js';
import { answer, DEFAULT_DRAFT_DELAY } from './session-requests.js';
import { createSessionTimer } from './session-timer.js';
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
function describeDraft(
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
  const timer = createSessionTimer(draftDelay);
  const reading = new AbortController();
  let offer: WorkbookDraft | null = null;
  function write(draft: Omit<WorkbookDraft, 'savedAt'> | null) {
    timer.stop();
    if (adapter && draft)
      queueWrite(adapter, workbookId, {
        ...draft,
        content: copyWorkbook(draft.content),
        savedAt: now(),
      });
  }
  return {
    describe: (revision: string | undefined) => describeDraft(offer, revision),
    restoreOffer() {
      if (!offer) return null;
      const restored = { content: copyWorkbook(offer.content), baseRevision: offer.baseRevision };
      offer = null;
      return restored;
    },
    dismissOffer() {
      const present = offer !== null;
      offer = null;
      return present;
    },
    stop() {
      reading.abort();
      timer.stop();
    },
    setDelay: timer.setDelay,
    write,
    schedule(read: () => Omit<WorkbookDraft, 'savedAt'> | null) {
      if (!adapter) return;
      timer.schedule(() => write(read()));
    },
    clear() {
      reading.abort();
      offer = null;
      timer.stop();
      if (adapter) queueWrite(adapter, workbookId, null);
    },
    async loadOffer(eligible: () => boolean, notify: () => void) {
      const { signal } = reading;
      if (!adapter || signal.aborted) return;
      const result = await answer(async () => {
        await pendingWrites.get(adapter)?.get(workbookId);
        return signal.aborted ? { ok: true, value: null } : adapter.get(workbookId);
      }, signal);
      if (!signal.aborted && result.ok && result.value && eligible()) {
        offer = result.value;
        notify();
      }
    },
  };
}
