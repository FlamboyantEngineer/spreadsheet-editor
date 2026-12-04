// Browsers and Node clamp longer timeouts to a short delay.
const MAX_TIMEOUT = 2 ** 31 - 1;

/** A pending autosave or recovery write can change delay without losing its latest callback. */
export function createSessionTimer(initialDelay: number) {
  let delay = initialDelay;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let pending: (() => void) | null = null;
  function stop() {
    clearTimeout(timer);
    timer = undefined;
    pending = null;
  }
  function schedule(action: () => void) {
    stop();
    pending = action;
    if (!Number.isFinite(delay)) return;
    function arm(remaining: number) {
      timer = setTimeout(
        () => {
          if (remaining > MAX_TIMEOUT) arm(remaining - MAX_TIMEOUT);
          else {
            stop();
            action();
          }
        },
        Math.min(remaining, MAX_TIMEOUT),
      );
    }
    arm(delay);
  }
  return {
    stop,
    schedule,
    setDelay: (next: number) => {
      if (next === delay) return;
      delay = next;
      if (pending) schedule(pending);
    },
  };
}
