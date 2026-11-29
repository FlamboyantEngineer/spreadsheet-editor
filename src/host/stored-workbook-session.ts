import type { WorkbookChangeContext } from '../model/operations.js';
import { requireDefined } from '../model/require-defined.js';
import { copyWorkbook, type Workbook } from '../model/workbook.js';
import type { SavedState, StoredWorkbook } from './adapters.js';
import { createSessionDrafts } from './session-drafts.js';
import {
  closedError,
  DEFAULT_AUTOSAVE_DELAY,
  DEFAULT_DRAFT_DELAY,
  HostRequestError,
  readStored,
  requestSessionSave,
} from './session-requests.js';
import { watchStoredWorkbook } from './session-store-updates.js';
import { createSessionTimer } from './session-timer.js';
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
  private readonly lifetime = new AbortController();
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
  private readonly updates: ReturnType<typeof watchStoredWorkbook>;
  /** The local revision of the latest accepted change, and the latest one a save answer covers. */
  private localRevision = 0;
  private savedThrough = 0;
  private inFlight: Promise<void> | null = null;
  private takingStored: Promise<void> | null = null;
  private readonly autosave: ReturnType<typeof createSessionTimer>;
  private stopLifecycle: (() => void) | undefined;
  private snapshot: WorkbookSessionSnapshot;

  constructor(private readonly options: WorkbookSessionOptions) {
    this.workbookId = options.workbookId;
    this.drafts = createSessionDrafts(options);
    this.snapshot = this.makeSnapshot();
    this.autosave = createSessionTimer(options.autosaveDelay ?? DEFAULT_AUTOSAVE_DELAY);
    this.updates = watchStoredWorkbook(
      { ...options, signal: this.lifetime.signal },
      () =>
        this.lifetime.signal.aborted || this.unsaved || this.inFlight || this.takingStored
          ? null
          : this.stored,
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
    if (this.lifetime.signal.aborted) throw closedError();
    if (!this.stored) throw new Error('The workbook is not loaded.');
    this.tracker.record(context.transactionId, this.localRevision + 1);
    this.accept(next);
  };

  private accept(next: Workbook) {
    this.localRevision++;
    this.current = next;
    const { phase } = this.state;
    // A status subscriber may save or close synchronously and cancel these timers.
    this.drafts.schedule(this.recoveryDraft);
    this.scheduleAutosave();
    this.setStatus(
      phase === 'saving' || phase === 'conflict' || phase === 'error' ? {} : { phase: 'dirty' },
    );
  }

  readonly acknowledge = (transactionId: string) => {
    if (this.lifetime.signal.aborted) return;
    const revision = this.tracker.acknowledge(transactionId);
    if (revision === undefined || revision <= this.savedThrough) return;
    this.savedThrough = revision;
    if (!this.unsaved) this.drafts.clear();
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
    const latest = await readStored(this.options, this.lifetime.signal);
    if (!latest.ok) throw new HostRequestError(latest.error);
    this.updates.remember(latest.value);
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

  private async discardChanges(requested: number, retry = true): Promise<void> {
    if (this.lifetime.signal.aborted) return;
    await this.inFlight?.catch(() => {});
    const result = await readStored(this.options, this.lifetime.signal);
    if (this.lifetime.signal.aborted) return;
    if (this.localRevision !== requested)
      throw new Error('The workbook changed while opening the stored copy. Try again.');
    if (!result.ok) {
      this.setStatus({ phase: 'error', error: result.error });
      throw new HostRequestError(result.error);
    }
    if (this.unsaved && this.updates.isOlder(result.value, this.stored)) {
      if (retry) return this.discardChanges(requested, false);
      throw new Error('The store returned an older workbook. Try opening the stored copy again.');
    }
    this.savedThrough = requested;
    this.tracker.forgetThrough(requested);
    this.autosave.stop();
    this.drafts.clear();
    if (this.stored && this.stored.sequence > result.value.sequence)
      this.setStatus({ phase: 'saved', error: null });
    else this.adopt(result.value);
  }

  readonly restoreDraft = () => {
    if (this.lifetime.signal.aborted || !this.stored) return false;
    const recovered = this.drafts.restoreOffer();
    if (!recovered) return false;
    this.editBase = recovered.baseRevision;
    this.accept(recovered.content);
    return true;
  };

  readonly discardDraft = () => {
    if (this.lifetime.signal.aborted || !this.drafts.dismissOffer()) return;
    if (this.unsaved) this.drafts.write(this.recoveryDraft());
    else this.drafts.clear();
    this.emit();
  };

  readonly close = () => {
    if (this.lifetime.signal.aborted) return;
    this.lifetime.abort();
    this.autosave.stop();
    this.drafts.stop();
    this.updates.stop();
    this.stopLifecycle?.();
    this.listeners.clear();
  };

  private get unsaved() {
    return this.localRevision > this.savedThrough;
  }
  private makeSnapshot(): WorkbookSessionSnapshot {
    return {
      workbook: this.current,
      status: this.state,
      draft: this.drafts.describe(this.stored?.revision),
      localRevision: this.localRevision,
    };
  }
  private emit() {
    this.snapshot = this.makeSnapshot();
    for (const listener of [...this.listeners]) if (this.listeners.has(listener)) listener();
  }
  private setStatus(next: Partial<WorkbookSessionStatus>) {
    this.state = { ...this.state, dirty: this.unsaved, ...next };
    this.emit();
  }
  setDelays(autosaveDelay: number | undefined, draftDelay: number | undefined) {
    this.autosave.setDelay(autosaveDelay ?? DEFAULT_AUTOSAVE_DELAY);
    this.drafts.setDelay(draftDelay ?? DEFAULT_DRAFT_DELAY);
  }

  private scheduleAutosave() {
    this.autosave.stop();
    const { phase } = this.state;
    if (this.lifetime.signal.aborted || phase === 'conflict' || phase === 'error') return;
    this.autosave.schedule(() => void this.run(true).catch(() => {}));
  }
  private readonly recoveryDraft = () =>
    this.current && this.editBase !== null && this.unsaved
      ? { content: this.current, baseRevision: this.editBase }
      : null;

  private saved(value: SavedState, covered: number) {
    this.stored = value;
    this.editBase = value.revision;
    this.savedThrough = Math.max(this.savedThrough, covered);
    this.tracker.forgetThrough(covered);
    if (this.unsaved) this.drafts.write(this.recoveryDraft());
    else this.drafts.clear();
    this.setStatus({
      phase: this.unsaved ? 'dirty' : 'saved',
      revision: value.revision,
      error: null,
    });
    if (this.unsaved) this.scheduleAutosave();
  }
  private covered(current?: StoredWorkbook) {
    if (current && current.sequence > (this.stored?.sequence ?? -1)) this.adopt(current);
    else this.setStatus({ phase: 'saved', error: null });
  }
  /** One save, retried with backoff while an autosave finds the store unavailable. */
  private async saveOnce(automatic: boolean, baseRevision: string): Promise<void> {
    const covered = this.localRevision,
      content = copyWorkbook(requireDefined(this.current));
    this.setStatus({ phase: 'saving', automatic, error: null });
    const result = await requestSessionSave(
      () => this.options.workbooks.save(this.workbookId, { content, baseRevision }),
      () => automatic && this.savedThrough < covered,
      this.lifetime.signal,
    );
    if (this.lifetime.signal.aborted) throw closedError();
    if (!result.ok) {
      if (result.error.current) this.updates.remember(result.error.current);
      if (!this.unsaved) return this.covered(result.error.current);
      const { error } = result;
      if (automatic && error.kind === 'unavailable' && this.savedThrough >= covered)
        return this.setStatus({ phase: 'dirty', error: null });
      this.setStatus({ phase: error.kind === 'conflict' ? 'conflict' : 'error', error });
      throw new HostRequestError(error);
    }
    this.saved(result.value, covered);
  }

  /** Saves until an answer covers every change accepted before it was asked for. */
  private run(automatic: boolean, baseRevision?: string): Promise<void> {
    if (this.lifetime.signal.aborted) return Promise.reject(closedError());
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
    this.autosave.stop();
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

  private async load(): Promise<boolean> {
    const result = await readStored(this.options, this.lifetime.signal);
    if (this.lifetime.signal.aborted) return false;
    if (!result.ok && !this.stored) {
      this.updates.stop();
      this.setStatus({ phase: 'unavailable', error: result.error });
      return false;
    }

    const sequence = this.stored?.sequence ?? -Infinity;
    if (result.ok && !this.unsaved && result.value.sequence > sequence) this.adopt(result.value);
    await Promise.all([
      this.drafts.loadOffer(
        () => !this.localRevision,
        () => this.emit(),
      ),
      this.updates.refresh(),
    ]);
    return !this.lifetime.signal.aborted;
  }
  private adopt(value: StoredWorkbook) {
    if (!this.stored) {
      this.updates.start();
      this.stopLifecycle = this.options.lifecycle?.subscribe((event) => {
        if (event !== 'visible' && this.unsaved) void this.run(true).catch(() => {});
      });
    }
    this.current = value.content;
    this.editBase = value.revision;
    this.stored = { revision: value.revision, sequence: value.sequence };
    this.setStatus({ phase: 'saved', revision: value.revision, error: null });
  }
}
