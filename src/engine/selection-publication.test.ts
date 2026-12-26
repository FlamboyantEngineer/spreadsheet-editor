import { describe, expect, it, vi } from 'vitest';
import { requireDefined } from '../model/require-defined.js';
import { createSelectionPublication } from './selection-publication.js';

/** Columns A to `x` of the first 100 rows. */
const columnsTo = (x: number) => ({ x1: 0, y1: 0, x2: x, y2: 99 });

describe('SE-UI-1.1 and SE-CHROME-5.1: bounded selection publication', () => {
  it('coalesces pointer bursts once per frame and publishes final selection', () => {
    const frames = new Map<number, FrameRequestCallback>();
    let id = 0;
    const publish = vi.fn();
    const selections = createSelectionPublication(
      publish,
      (callback) => {
        frames.set(++id, callback);
        return id;
      },
      (request) => frames.delete(request),
    );
    selections.start(4);
    for (let x = 0; x < 26; x++) selections.update(columnsTo(x));
    selections.start(8);
    selections.finish(8);
    expect(selections.dragging).toBe(true);
    expect(publish).not.toHaveBeenCalled();
    expect(frames.size).toBe(1);
    requireDefined(frames.values().next().value)(0);
    expect(publish).toHaveBeenCalledExactlyOnceWith(columnsTo(25));
    selections.update(columnsTo(24));
    selections.finish();
    expect(publish).toHaveBeenCalledTimes(2);
    expect(publish).toHaveBeenLastCalledWith(columnsTo(24));
    selections.update(columnsTo(1));
    expect(publish).toHaveBeenCalledTimes(3);
    selections.dispose();
  });

  it('publishes the final selection after its last animation frame and cancels on disposal', () => {
    let callback: FrameRequestCallback | undefined;
    const publish = vi.fn(),
      cancel = vi.fn();
    const selections = createSelectionPublication(
      publish,
      (next) => ((callback = next), 1),
      cancel,
    );
    const range = { x1: 0, y1: 0, x2: 25, y2: 99 };
    selections.start(4);
    selections.update(range);
    requireDefined(callback)(0);
    selections.finish();
    expect(publish).toHaveBeenCalledTimes(2);
    expect(publish).toHaveBeenLastCalledWith(range);
    selections.start(4);
    selections.update(range);
    selections.dispose();
    expect(cancel).toHaveBeenCalledWith(1);
    expect(publish).toHaveBeenCalledTimes(2);
  });
});
