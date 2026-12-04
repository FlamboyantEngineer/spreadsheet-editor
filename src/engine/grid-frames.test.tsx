// @vitest-environment jsdom
import { act, render } from '@testing-library/react';
import { afterEach, expect, it, vi } from 'vitest';
import { INITIAL_SELECTION } from '../model/editing.js';
import { createWorkbook } from '../model/workbook.js';
import { WorkbookGrid } from './workbook-grid.js';

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

it('SE-CHROME-5.1 remeasures the grid after Strict Mode restarts its effects', async () => {
  vi.useFakeTimers();
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      disconnect() {}
    },
  );
  const props = {
    worksheet: createWorkbook().worksheets[0],
    selection: INITIAL_SELECTION,
    onViewportChange: vi.fn(),
    onClipboardCopy: vi.fn(),
    onClipboardPaste: vi.fn(),
    onChange: vi.fn(),
    onController: vi.fn(),
    onContextMenu: vi.fn(),
    onSelectionChange: vi.fn(),
    onDelete: vi.fn(),
    onCommentRequest: vi.fn(),
  };
  const view = render(<WorkbookGrid {...props} />, { reactStrictMode: true });
  await act(() => vi.advanceTimersToNextFrame());
  expect(props.onViewportChange).toHaveBeenCalledOnce();
  view.rerender(<WorkbookGrid {...props} zoom={125} />);
  await act(() => vi.advanceTimersToNextFrame());
  expect(props.onViewportChange).toHaveBeenCalledTimes(2);
  view.unmount();
  // Builds the real 100-row grid twice under Strict Mode in jsdom: about 5 s on a busy runner.
}, 30_000);
