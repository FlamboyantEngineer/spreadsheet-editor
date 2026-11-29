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
    if (Number.isFinite(delay))
      timer = setTimeout(() => {
        stop();
        action();
      }, delay);
  }
  return {
    stop,
    schedule,
    setDelay(next: number) {
      if (next === delay) return;
      delay = next;
      if (pending) schedule(pending);
    },
  };
}
