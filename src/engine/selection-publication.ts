import type { JSpreadsheetSelectionRange } from './jspreadsheet-types.js';

/** Pointer drags publish a bounded amount of React work; keyboard navigation is immediate. */
export function createSelectionPublication(
  publish: (range: JSpreadsheetSelectionRange) => void,
  request: (callback: FrameRequestCallback) => number = requestAnimationFrame,
  cancel: (request: number) => void = cancelAnimationFrame,
) {
  let pointerId: number | null = null;
  let pending: JSpreadsheetSelectionRange | null = null;
  let last: JSpreadsheetSelectionRange | null = null;
  let frame = 0;
  function flush() {
    if (frame) cancel(frame);
    frame = 0;
    const range = pending;
    pending = null;
    if (range) publish(range);
  }
  return {
    get dragging() {
      return pointerId !== null;
    },
    start(id: number) {
      if (pointerId !== null) return;
      pointerId = id;
      last = null;
    },
    update(range: JSpreadsheetSelectionRange) {
      if (pointerId === null) {
        publish(range);
        return;
      }
      last = range;
      pending = range;
      if (!frame) frame = request(flush);
    },
    finish(id?: number) {
      if (id !== undefined && id !== pointerId) return;
      // Also used for cancellation, lost capture and window blur. A final delivered
      // vendor selection must never disappear just because its frame was cancelled.
      if (pointerId !== null) pending = last;
      pointerId = null;
      flush();
      last = null;
    },
    dispose() {
      if (frame) cancel(frame);
      frame = 0;
      pending = null;
      last = null;
      pointerId = null;
    },
  };
}
