import { deferred } from '../model/deferred.js';
import type { HostError, HostResult, WorkbookStoreAdapter } from './adapters.js';

// Timing and failures shared by a workbook session's loads and saves.
export const DEFAULT_AUTOSAVE_DELAY = 1000;
export const DEFAULT_DRAFT_DELAY = 300;
/** Autosaves retry an unavailable store, with backoff, for this long. */
const RETRY_WINDOW = 30_000;

function failure(cause: unknown): HostError {
  return { kind: 'unavailable', message: cause instanceof Error ? cause.message : undefined };
}

export class HostRequestError extends Error {
  constructor(readonly error: HostError) {
    super(error.message ?? `The workbook could not be saved (${error.kind}).`);
  }
}

export const closedError = () => new Error('The workbook session has closed.');
function waitForRetry(milliseconds: number, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    const cancel = () => {
      clearTimeout(timer);
      reject(closedError());
    };
    const timer = setTimeout(() => {
      signal.removeEventListener('abort', cancel);
      resolve();
    }, milliseconds);
    signal.addEventListener('abort', cancel, { once: true });
  });
}

/** The answer to a request the closed session no longer waits for. */
function closed(): HostResult<never> {
  return { ok: false, error: failure(closedError()) };
}

/** A host request's answer; a request that throws answers that the store is unavailable. */
export async function answer<T>(
  request: () => Promise<HostResult<T>>,
  signal: AbortSignal,
): Promise<HostResult<T>> {
  if (signal.aborted) return closed();
  const ended = deferred<HostResult<never>>();
  const cancel = () => ended.resolve(closed());
  signal.addEventListener('abort', cancel, { once: true });
  try {
    return await Promise.race([request(), ended.promise]);
  } catch (error) {
    return { ok: false, error: failure(error) };
  } finally {
    signal.removeEventListener('abort', cancel);
  }
}

/** Read one stored workbook until the session closes, even if the adapter ignores its signal. */
export function readStored(
  { workbooks, workbookId }: { workbooks: WorkbookStoreAdapter; workbookId: string },
  signal: AbortSignal,
) {
  return answer(() => workbooks.load(workbookId, signal), signal);
}

/** Retry an automatic save against its original base while the store is temporarily unavailable. */
export async function requestSessionSave<T>(
  request: () => Promise<HostResult<T>>,
  mayRetry: () => boolean,
  signal: AbortSignal,
): Promise<HostResult<T>> {
  const started = performance.now();
  let delay = 500;
  while (true) {
    if (signal.aborted) throw closedError();
    const result = await answer(request, signal);
    if (signal.aborted) throw closedError();
    const remaining = started + RETRY_WINDOW - performance.now();
    if (result.ok || !mayRetry() || result.error.kind !== 'unavailable' || remaining <= 0)
      return result;
    await waitForRetry(Math.min(delay, remaining), signal);
    if (!mayRetry() || performance.now() > started + RETRY_WINDOW) return result;
    delay = Math.min(4000, delay * 2);
  }
}
