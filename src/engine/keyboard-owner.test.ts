// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { keyboardOwnerSlot, releaseJSpreadsheetKeyboardOwner } from './jspreadsheet-measures.js';
import type { JSpreadsheetWorksheetInstance } from './jspreadsheet-types.js';

const vendor = keyboardOwnerSlot;
afterEach(() => {
  vendor.current = null;
  document.body.replaceChildren();
});

it('SE-HOST-1.1: late grid teardown cannot release a newer keyboard owner', () => {
  // Ownership compares worksheets by identity; neither needs an element.
  const old: JSpreadsheetWorksheetInstance = {};
  const next: JSpreadsheetWorksheetInstance = {};
  vendor.current = next;
  expect(releaseJSpreadsheetKeyboardOwner(old)).toBeNull();
  expect(vendor.current).toBe(next);
  const restore = releaseJSpreadsheetKeyboardOwner(next);
  expect(vendor.current).toBeNull();
  restore?.();
  expect(vendor.current).toBe(next);
});
