/** Each registration has its own lifetime, even when two consumers share the same callback. */
export function subscribe<Args extends unknown[]>(
  listeners: Set<(...args: Args) => void>,
  callback: (...args: Args) => void,
) {
  const registration = (...args: Args) => callback(...args);
  listeners.add(registration);
  return () => listeners.delete(registration);
}

/** Deliver to the listeners present at the start unless they have already unsubscribed. */
export function notifyRegistered<T>(listeners: Set<T>, deliver: (listener: T) => void) {
  let firstFailure: { error: unknown } | undefined;
  // A snapshot: listeners may unsubscribe others while being notified.
  // oxlint-disable-next-line unicorn/no-useless-spread -- the copy is the snapshot
  for (const listener of [...listeners]) {
    if (!listeners.has(listener)) continue;
    try {
      deliver(listener);
    } catch (error) {
      firstFailure ??= { error };
    }
  }
  if (firstFailure) throw firstFailure.error;
}
