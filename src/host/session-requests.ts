import type { HostError, HostResult } from './adapters.js';

// Timing and failures shared by a workbook session's loads and saves.
export const DEFAULT_AUTOSAVE_DELAY = 1000;
export const DEFAULT_DRAFT_DELAY = 300;
/** Autosaves retry an unavailable store, with backoff, for this long. */
const RETRY_WINDOW = 30_000;

export type Timer = ReturnType<typeof setTimeout>;

function failure(error: unknown): HostError {
  return { kind: 'unavailable', message: error instanceof Error ? error.message : undefined };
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

/** A host request's answer; a request that throws answers that the store is unavailable. */
export async function answer<T>(request: () => Promise<HostResult<T>>): Promise<HostResult<T>> {
  try {
    return await request();
  } catch (error) {
    return { ok: false, error: failure(error) };
  }
}

/** Retry an automatic save against its original base while the store is temporarily unavailable. */
export async function requestSessionSave<T>(
  request: () => Promise<HostResult<T>>,
  automatic: boolean,
  signal: AbortSignal,
): Promise<HostResult<T>> {
  const started = Date.now();
  let delay = 500;
  while (true) {
    if (signal.aborted) throw closedError();
    const result = await answer(request);
    if (signal.aborted) throw closedError();
    const remaining = started + RETRY_WINDOW - Date.now();
    if (result.ok || !automatic || result.error.kind !== 'unavailable' || remaining <= 0)
      return result;
    await waitForRetry(Math.min(delay, remaining), signal);
    if (Date.now() > started + RETRY_WINDOW) return result;
    delay = Math.min(4000, delay * 2);
  }
}
