import type { WorkbookChangeContext } from '../model/operations.js';
import { requireDefined } from '../model/require-defined.js';
import { copyWorkbook, type Workbook } from '../model/workbook.js';
import type { HostError, SavedState, StoredWorkbook, WorkbookDraft } from './adapters.js';
import { createSessionDrafts } from './session-drafts.js';
import {
  answer,
  closedError,
  DEFAULT_AUTOSAVE_DELAY,
  HostRequestError,
  requestSessionSave,
  type Timer,
} from './session-requests.js';
import { watchStoredWorkbook } from './session-store-updates.js';
import { createTransactionReceiptTracker } from './transaction-receipts.js';
import type {
  WorkbookSession,
  WorkbookSessionOptions,
  WorkbookSessionSnapshot,
  WorkbookSessionStatus,
} from './workbook-session.js';

/**
 * The session behind `createWorkbookSession`. Its members are bound, so the editor can pass them
 * on as callbacks.
 */
export class StoredWorkbookSession implements WorkbookSession {
  readonly workbookId: string;
  readonly ready: Promise<boolean>;
  private readonly listeners = new Set<() => void>();
  private readonly loading = new AbortController();
  private readonly tracker = createTransactionReceiptTracker();
  private readonly drafts: ReturnType<typeof createSessionDrafts>;
  private current: Workbook | null = null;
  private stored: SavedState | null = null;
  private editBase: string | null = null;
  private state: WorkbookSessionStatus = {
    phase: 'loading',
    revision: null,
    dirty: false,
    automatic: false,
    error: null,
  };
  private snapshot: WorkbookSessionSnapshot = {
    workbook: null,
    status: this.state,
    draft: null,
    localRevision: 0,
  };
  private offer: WorkbookDraft | null = null;
  private readonly updates: ReturnType<typeof watchStoredWorkbook>;
  private closed = false;
  /** The local revision of the latest accepted change, and the latest one a save answer covers. */
  private localRevision = 0;
  private savedThrough = 0;
  private inFlight: Promise<void> | null = null;
  private takingStored: Promise<void> | null = null;
  private autosaveTimer: Timer | null = null;
  private stopLifecycle: (() => void) | undefined;

  constructor(private readonly options: WorkbookSessionOptions) {
    this.workbookId = options.workbookId;
    this.drafts = createSessionDrafts(options);
    this.updates = watchStoredWorkbook(
      { ...options, signal: this.loading.signal },
      () =>
        this.closed || this.unsaved || this.inFlight || this.takingStored ? null : this.stored,
      (value) => this.adopt(value),
    );
    this.ready = this.load();
  }

  readonly workbook = () => this.current;
  readonly status = () => this.state;
  readonly getSnapshot = () => this.snapshot;
  readonly draft = () => this.snapshot.draft;
  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  };

  readonly change = (next: Workbook, context: WorkbookChangeContext) => {
    if (this.closed) throw closedError();
    if (!this.stored) throw new Error('The workbook is not loaded.');
    this.tracker.record(context.transactionId, this.localRevision + 1);
    this.localRevision++;
    this.current = next;
    const { phase } = this.state;
    this.setStatus(
      phase === 'saving' || phase === 'conflict' || phase === 'error' ? {} : { phase: 'dirty' },
    );
    this.scheduleDraft();
    this.scheduleAutosave();
  };

  readonly acknowledge = (transactionId: string) => {
    const revision = this.tracker.acknowledge(transactionId);
    if (revision === undefined || revision <= this.savedThrough) return;
    this.savedThrough = revision;
    if (this.localRevision === this.savedThrough) this.drafts.clear();
    if (!this.unsaved && this.state.phase !== 'saving') {
      this.covered(this.state.error?.current);
      void this.updates.refresh();
    } else this.setStatus({});
  };

  readonly save = () => this.run(false);

  readonly flush = async () => {
    const requested = this.localRevision;
    while (this.savedThrough < requested) await this.run(false);
  };

  readonly keepMine = async () => {
    if (this.state.phase !== 'conflict' || !this.stored) return;
    const conflict = this.state.error;
    if (conflict?.current) return this.run(false, conflict.current.revision);
    const latest = await this.readStored();
    if (!latest.ok) throw new HostRequestError(latest.error);
    if (this.state.error === conflict) await this.run(false, latest.value.revision);
  };

  readonly takeStored = () => {
    const requested = this.localRevision;
    return (this.takingStored ??= Promise.resolve()
      .then(() => this.discardChanges(requested))
      .finally(async () => {
        this.takingStored = null;
        if (this.unsaved) this.scheduleAutosave();
        else await this.updates.refresh();
      }));
  };

  private async discardChanges(requested: number) {
    if (this.closed) return;
    await this.inFlight?.catch(() => {});
    const result = await this.readStored();
    if (this.closed) return;
    if (this.localRevision !== requested)
      throw new Error('The workbook changed while opening the stored copy. Try again.');
    if (!result.ok) {
      this.setStatus({ phase: 'error', error: result.error });
      throw new HostRequestError(result.error);
    }
    this.savedThrough = requested;
    this.tracker.forgetThrough(requested);
    this.stopAutosave();
    this.drafts.clear();
    this.adopt(result.value);
  }

  readonly restoreDraft = () => {
    if (!this.offer || this.closed || !this.stored) return false;
    this.current = copyWorkbook(this.offer.content);
    this.editBase = this.offer.baseRevision;
    this.offer = null;
    this.localRevision++;
    this.tracker.record(`draft:${this.localRevision}`, this.localRevision);
    this.setStatus({ phase: 'dirty' });
    this.scheduleDraft();
    this.scheduleAutosave();
    return true;
  };

  readonly discardDraft = () => {
    if (!this.offer) return;
    this.offer = null;
    this.drafts.clear();
    this.emit();
  };

  readonly close = () => {
    if (this.closed) return;
    this.closed = true;
    this.loading.abort();
    this.stopAutosave();
    this.drafts.stop();
    this.updates.stop();
    this.stopLifecycle?.();
    this.listeners.clear();
  };

  private get unsaved() {
    return this.localRevision > this.savedThrough;
  }
  private emit() {
    this.snapshot = {
      workbook: this.current,
      status: this.state,
      draft: this.offer && {
        baseRevision: this.offer.baseRevision,
        savedAt: this.offer.savedAt,
        stale: this.offer.baseRevision !== this.stored?.revision,
      },
      localRevision: this.localRevision,
    };
    for (const listener of [...this.listeners]) listener();
  }
  private setStatus(next: Partial<WorkbookSessionStatus>) {
    this.state = { ...this.state, dirty: this.unsaved, ...next };
    this.emit();
  }
  private idlePhase() {
    return this.unsaved ? 'dirty' : 'saved';
  }
  private stopAutosave() {
    if (this.autosaveTimer) clearTimeout(this.autosaveTimer);
    this.autosaveTimer = null;
  }

  private scheduleAutosave() {
    this.stopAutosave();
    const { phase } = this.state;
    if (this.closed || phase === 'conflict' || phase === 'error') return;
    const delay = this.options.autosaveDelay ?? DEFAULT_AUTOSAVE_DELAY;
    if (!Number.isFinite(delay)) return;
    this.autosaveTimer = setTimeout(() => {
      this.autosaveTimer = null;
      void this.run(true).catch(() => {});
    }, delay);
  }
  private scheduleDraft() {
    this.drafts.schedule(() =>
      this.current && this.editBase !== null && this.unsaved
        ? { content: this.current, baseRevision: this.editBase }
        : null,
    );
  }

  private saved(value: SavedState, covered: number) {
    this.stored = value;
    this.editBase = value.revision;
    this.savedThrough = Math.max(this.savedThrough, covered);
    this.tracker.forgetThrough(covered);
    if (this.localRevision === this.savedThrough) this.drafts.clear();
    this.setStatus({ phase: this.idlePhase(), revision: value.revision, error: null });
    if (this.unsaved) this.scheduleAutosave();
  }
  private covered(current?: StoredWorkbook) {
    if (current && current.sequence > (this.stored?.sequence ?? -1)) this.adopt(current);
    else this.setStatus({ phase: 'saved', error: null });
  }
  private refused(error: HostError): never {
    this.setStatus({ phase: error.kind === 'conflict' ? 'conflict' : 'error', error });
    throw new HostRequestError(error);
  }

  /** One save, retried with backoff while an autosave finds the store unavailable. */
  private async saveOnce(automatic: boolean, baseRevision: string): Promise<void> {
    const covered = this.localRevision,
      content = copyWorkbook(requireDefined(this.current));
    this.setStatus({ phase: 'saving', automatic, error: null });
    const result = await requestSessionSave(
      () => this.options.workbooks.save(this.workbookId, { content, baseRevision }),
      automatic,
      this.loading.signal,
    );
    if (!result.ok) {
      if (!this.unsaved) return this.covered(result.error.current);
      this.refused(result.error);
    }
    this.saved(result.value, covered);
  }

  /** Saves until an answer covers every change accepted before it was asked for. */
  private run(automatic: boolean, baseRevision?: string): Promise<void> {
    if (this.closed) return Promise.reject(closedError());
    if (this.takingStored) return this.takingStored.then(() => this.run(automatic, baseRevision));
    if (!this.current || !this.stored)
      return Promise.reject(new Error('The workbook is not loaded.'));
    if (this.inFlight) {
      const requested = this.localRevision;
      return this.inFlight.then(() =>
        this.savedThrough < requested ? this.run(automatic) : undefined,
      );
    }
    const { phase } = this.state;
    if ((phase === 'conflict' && baseRevision === undefined) || (automatic && phase === 'error'))
      return Promise.reject(new HostRequestError(this.state.error ?? { kind: 'conflict' }));
    if (!this.unsaved) return Promise.resolve();
    this.stopAutosave();
    const base = baseRevision ?? requireDefined(this.editBase);
    // Register the shared promise before a synchronous 'saving' listener can ask to save again.
    let start = () => {};
    const operation = new Promise<void>((resolve, reject) => {
      start = () => void this.saveOnce(automatic, base).then(resolve, reject);
    }).finally(() => {
      this.inFlight = null;
      void this.updates.refresh();
    });
    this.inFlight = operation;
    start();
    return operation;
  }

  private async offerDraft() {
    const kept = await this.drafts.read();
    if (this.closed || this.localRevision || !kept) return;
    this.offer = kept;
    this.emit();
  }
  private readStored() {
    return answer(() => this.options.workbooks.load(this.workbookId, this.loading.signal));
  }
  private async load(): Promise<boolean> {
    const result = await this.readStored();
    if (this.closed) return false;
    if (!result.ok) {
      this.updates.stop();
      this.setStatus({ phase: 'unavailable', error: result.error });
      return false;
    }
    this.stopLifecycle = this.options.lifecycle?.subscribe((event) => {
      if (event !== 'visible' && this.unsaved) void this.run(true).catch(() => {});
    });
    this.adopt(result.value);
    await Promise.all([this.offerDraft(), this.updates.refresh()]);
    return !this.closed;
  }
  private adopt(value: StoredWorkbook) {
    this.current = value.content;
    this.editBase = value.revision;
    this.stored = { revision: value.revision, sequence: value.sequence };
    this.setStatus({ phase: this.idlePhase(), revision: value.revision, error: null });
  }
}
