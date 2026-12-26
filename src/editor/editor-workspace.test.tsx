// @vitest-environment jsdom
import { render, screen } from '@testing-library/react';
import { userEvent } from '@testing-library/user-event';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { createWorkbook } from '../model/workbook.js';
import { SpreadsheetEditor } from './spreadsheet-editor.js';

// The editor renders the real grid in jsdom, slower than the default budget allows on CI.
vi.setConfig({ testTimeout: 30_000 });

// jsdom has no ResizeObserver and no animations; layout is covered in Chromium.
beforeEach(() => {
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      unobserve() {}
      disconnect() {}
    },
  );
  Element.prototype.getAnimations = () => [];
});
afterEach(() => {
  vi.unstubAllGlobals();
  Reflect.deleteProperty(Element.prototype, 'getAnimations');
});

it('SE-CHROME-2.1: a worksheet tab restores the cell selected since the tabs were drawn', async () => {
  const user = userEvent.setup();
  const workbook = createWorkbook([
    ['1', '2'],
    ['3', '4'],
  ]);
  const [sheet] = workbook.worksheets;
  workbook.worksheets.push({ ...structuredClone(sheet), id: 'sheet-2', name: 'Totals' });
  render(<SpreadsheetEditor defaultValue={workbook} />);
  const address = screen.getByRole<HTMLInputElement>('textbox', {
    name: 'Selected cell or range',
  });
  await user.clear(address);
  await user.type(address, 'B2{Enter}');
  await user.click(screen.getByRole('tab', { name: 'Totals' }));
  expect(address.value).toBe('A1');
  await user.click(screen.getByRole('tab', { name: sheet.name }));
  expect(address.value).toBe('B2');
});
