import { isNumber, isObject, isString } from '../model/decoding.js';
import { deferred } from '../model/deferred.js';
import { assertWorkbook, DEFAULT_WORKBOOK_LIMITS, type Workbook } from '../model/workbook.js';
import { calculateWorkbook, type CalculationOptions, type FormulaHost } from './evaluator.js';
import { DEFAULT_INTEGER_DIGITS } from './integer-digits.js';
import type { CalculationProvider } from './provider.js';
import { assertCalculationResult } from './result-validation.js';

export { assertCalculationResult } from './result-validation.js';

interface CalculationRequest {
  schemaVersion: 1;
  requestId: string;
  workbook: Workbook;
  options?: CalculationOptions;
}

/** Defaults for wire bodies. The minimum also accommodates framing for very small workbooks. */
const REQUEST_BYTES_PER_CELL = 64,
  RESPONSE_BYTES_PER_CELL = 256,
  MINIMUM_BODY_BYTES = 1024;

const defaultBodyLimit = (maxCells: number | undefined, bytesPerCell: number) =>
  Math.max(MINIMUM_BODY_BYTES, (maxCells ?? DEFAULT_WORKBOOK_LIMITS.maxCells) * bytesPerCell);

class BodyTooLargeError extends RangeError {}

/** The body's JSON object, or null when it holds another JSON value. */
async function readJson(
  body: ReadableStream<Uint8Array> | null,
  maxBytes: number,
  signal?: AbortSignal,
): Promise<object | null> {
  if (!body) {
    signal?.throwIfAborted();
    throw new TypeError('Missing JSON body.');
  }
  const reader = body.getReader(),
    decoder = new TextDecoder();
  const cancel = () => {
    void reader.cancel().catch(() => {});
  };
  signal?.addEventListener('abort', cancel, { once: true });
  let size = 0,
    text = '';
  try {
    if (signal?.aborted) {
      cancel();
      signal.throwIfAborted();
    }
    for (;;) {
      const { value, done } = await reader.read();
      signal?.throwIfAborted();
      if (done) break;
      size += value.byteLength;
      if (size > maxBytes) {
        cancel();
        throw new BodyTooLargeError('JSON body exceeds the byte limit.');
      }
      text += decoder.decode(value, { stream: true });
    }
    const parsed: unknown = JSON.parse(text + decoder.decode());
    return isObject(parsed) ? parsed : null;
  } catch (error) {
    signal?.throwIfAborted();
    throw error;
  } finally {
    signal?.removeEventListener('abort', cancel);
    reader.releaseLock();
  }
}

function releaseResponse(response: Response) {
  void response.body?.cancel().catch(() => {});
}

/** A host fetch may ignore the signal. Release its eventual response if the caller already left. */
async function waitForResponse(request: Promise<Response>, signal?: AbortSignal) {
  if (!signal) return request;
  const aborted = deferred<never>();
  const cancel = () => aborted.reject(signal.reason);
  signal.addEventListener('abort', cancel, { once: true });
  if (signal.aborted) cancel();
  try {
    return await Promise.race([
      aborted.promise,
      request.then((response) => {
        if (signal.aborted) {
          releaseResponse(response);
          signal.throwIfAborted();
        }
        return response;
      }),
    ]);
  } finally {
    signal.removeEventListener('abort', cancel);
  }
}

export interface HttpCalculatorOptions {
  fetch?: typeof globalThis.fetch;
  headers?: HeadersInit;
  credentials?: RequestCredentials;
  /** Defaults to 256 bytes per requested cell, with a 1 KiB minimum. */
  maxResponseBytes?: number;
}

export function createHttpCalculator(
  endpoint: string | URL,
  options: HttpCalculatorOptions = {},
): CalculationProvider {
  let sequence = 0;
  return {
    async calculate(workbook, calculationOptions, signal) {
      signal?.throwIfAborted();
      assertWorkbook(workbook, calculationOptions);
      const requestId = String(++sequence);
      const headers = new Headers(options.headers);
      headers.set('content-type', 'application/json');
      const request = (options.fetch ?? globalThis.fetch)(endpoint, {
        method: 'POST',
        headers,
        credentials: options.credentials ?? 'same-origin',
        signal,
        body: JSON.stringify({
          schemaVersion: 1,
          requestId,
          workbook,
          options: calculationOptions,
        } satisfies CalculationRequest),
      });
      const response = await waitForResponse(request, signal);
      if (!response.ok) {
        releaseResponse(response);
        signal?.throwIfAborted();
        throw new Error(`Calculation server returned HTTP ${response.status}.`);
      }
      const body = await readJson(
        response.body,
        options.maxResponseBytes ??
          defaultBodyLimit(calculationOptions?.maxCells, RESPONSE_BYTES_PER_CELL),
        signal,
      );
      if (!body || !('requestId' in body) || body.requestId !== requestId || !('result' in body))
        throw new TypeError('Calculation response has an invalid request id.');
      assertCalculationResult(body.result, workbook);
      signal?.throwIfAborted();
      return body.result;
    },
  };
}

export interface CalculationHandlerOptions {
  host?: FormulaHost;
  /** Server ceilings take precedence over caller-requested limits. */
  limits?: CalculationOptions;
  /** Defaults to 64 bytes per allowed cell, with a 1 KiB minimum. */
  maxRequestBytes?: number;
}

type NumericLimit = keyof Omit<CalculationOptions, 'timeZone' | 'wordSizeBits'>;
const LIMIT_DEFAULTS: Required<Pick<CalculationOptions, NumericLimit>> = {
  ...DEFAULT_WORKBOOK_LIMITS,
  maxOperations: 2_000_000,
  maxDepth: 128,
  maxIntegerDigits: DEFAULT_INTEGER_DIGITS,
  precision: 80,
};

const NUMERIC_LIMITS = Object.keys(LIMIT_DEFAULTS).filter(
  (key): key is NumericLimit => key in LIMIT_DEFAULTS,
);

function boundedLimit<T>(key: NumericLimit, value: T, ceilings: CalculationOptions): number {
  if (value !== undefined && (!isNumber(value) || !Number.isSafeInteger(value) || value < 1))
    throw new TypeError('Calculation options must be positive integers.');
  // Approximation precision is a requested value, bounded by the server's maximum.
  const ceiling = ceilings[key] ?? (key === 'precision' ? 1000 : LIMIT_DEFAULTS[key]);
  return Math.min(isNumber(value) ? value : LIMIT_DEFAULTS[key], ceiling);
}

function calendarContext(
  options: CalculationOptions | undefined,
  ceilings: CalculationOptions,
): Pick<CalculationOptions, 'timeZone' | 'wordSizeBits'> {
  const timeZone = ceilings.timeZone ?? options?.timeZone ?? 'UTC';
  if (!isString(timeZone) || timeZone.length > 100)
    throw new TypeError('Invalid calendar time zone.');
  try {
    new Intl.DateTimeFormat('en-US', { timeZone });
  } catch (error) {
    throw new TypeError('Invalid calendar time zone.', { cause: error });
  }
  const wordSizeBits = ceilings.wordSizeBits ?? options?.wordSizeBits;
  if (
    wordSizeBits !== undefined &&
    (!isString(wordSizeBits) ||
      !/^[1-9]\d{0,5}$/.test(wordSizeBits) ||
      BigInt(wordSizeBits) > 100000n)
  )
    throw new TypeError('Invalid wordSizeBits context.');
  const calendar: Pick<CalculationOptions, 'timeZone' | 'wordSizeBits'> = { timeZone };
  if (wordSizeBits !== undefined) calendar.wordSizeBits = wordSizeBits;
  return calendar;
}

/** Requested options as received: boundedLimit and calendarContext check each field. */
function boundedOptions(
  options: CalculationOptions | undefined,
  ceilings: CalculationOptions = {},
): CalculationOptions {
  if (options !== undefined && (!isObject(options) || Array.isArray(options)))
    throw new TypeError('Invalid calculation options.');
  const result: CalculationOptions = {};
  for (const key of NUMERIC_LIMITS) result[key] = boundedLimit(key, options?.[key], ceilings);
  return { ...result, ...calendarContext(options, ceilings) };
}

/** The request's workbook and bounded options, or a TypeError or RangeError. */
async function readCalculationRequest(request: Request, configuration: CalculationHandlerOptions) {
  const value = await readJson(
    request.body,
    configuration.maxRequestBytes ??
      defaultBodyLimit(configuration.limits?.maxCells, REQUEST_BYTES_PER_CELL),
  );
  if (!value) throw new TypeError('Invalid calculation request.');
  // A candidate: its version, id and options are checked below, and its workbook before
  // calculation.
  const body: Partial<CalculationRequest> = value;
  if (body.schemaVersion !== 1 || !isString(body.requestId) || body.requestId.length > 128)
    throw new TypeError('Invalid calculation request version or id.');
  const options = boundedOptions(body.options, configuration.limits);
  // calculateWorkbook validates the workbook against the bounded limits.
  if (body.workbook === undefined) throw new TypeError('Invalid calculation request workbook.');
  return { requestId: body.requestId, workbook: body.workbook, options };
}

function refusal(cause: unknown): Response {
  if (!(cause instanceof RangeError))
    return Response.json({ error: 'Invalid calculation request.' }, { status: 400 });
  // Say which limit was hit: the request's byte size, or a workbook or calculation limit.
  return Response.json(
    {
      error: 'Calculation request exceeds a configured limit.',
      limit: cause instanceof BodyTooLargeError ? 'requestBytes' : 'workbook',
      detail: cause.message,
    },
    { status: 413 },
  );
}

/** Fetch-standard route handler: mount behind the host's own routing and authorization. */
export async function handleCalculationRequest(
  request: Request,
  configuration: CalculationHandlerOptions = {},
): Promise<Response> {
  if (request.method !== 'POST')
    return Response.json({ error: 'Use POST.' }, { status: 405, headers: { allow: 'POST' } });
  if (
    request.headers.get('content-type')?.split(';', 1)[0].trim().toLowerCase() !==
    'application/json'
  )
    return Response.json({ error: 'Expected application/json.' }, { status: 415 });
  try {
    const { requestId, workbook, options } = await readCalculationRequest(request, configuration);
    const result = calculateWorkbook(workbook, options, configuration.host);
    return Response.json({ requestId, result }, { headers: { 'cache-control': 'no-store' } });
  } catch (error) {
    return refusal(error);
  }
}
