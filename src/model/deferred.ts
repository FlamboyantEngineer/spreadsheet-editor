/** A promise and the functions that settle it, for code that settles it from elsewhere. */
export function deferred<T>() {
  let resolve: (value: T | PromiseLike<T>) => void = requireSettler;
  let reject: (cause: unknown) => void = requireSettler;
  const promise = new Promise<T>((settleValue, settleError) => {
    resolve = settleValue;
    reject = settleError;
  });
  return { promise, resolve, reject };
}

/** The promise executor runs synchronously, so this placeholder is never called. */
function requireSettler(): never {
  throw new Error('A deferred promise was settled before its executor ran.');
}
