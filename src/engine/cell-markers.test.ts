// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { SpreadsheetSuggestion } from '../model/review.js';
import { createWorkbook } from '../model/workbook.js';
import { renderContributors, renderReviewMarkers } from './cell-markers.js';
import { renderCalculatedCells } from './cell-renderer.js';
import type { JSpreadsheetHostHandle } from './jspreadsheet-types.js';

function mergedGrid() {
  const table = document.createElement('table');
  const row = table.insertRow();
  row.insertCell();
  const anchor = row.insertCell();
  anchor.dataset.x = '0';
  anchor.dataset.y = '0';
  anchor.dataset.merged = 'true';
  anchor.colSpan = 2;
  const covered = row.insertCell();
  covered.dataset.x = '1';
  covered.dataset.y = '0';
  covered.style.display = 'none';
  const records = [
    [
      { element: anchor, x: 0, y: 0 },
      { element: anchor, x: 1, y: 0 },
    ],
  ];
  const engine = { records, rows: [{ element: row, y: 0 }] };
  const handle: JSpreadsheetHostHandle = { getInstance: () => [engine] };
  return { handle, anchor, covered, records };
}

const suggestion: SpreadsheetSuggestion = {
  id: 'suggestion',
  author: { id: 'author', name: 'Author' },
  createdAt: '2026-01-01',
  status: 'pending',
  changes: [],
  summary: 'Two cells',
};

describe('SE-REVIEW-2.1 and SE-REVIEW-7.1: grid markers identify distinct discussions on a sheet', () => {
  it('counts each thread and suggestion once on a merged cell', () => {
    const { handle, anchor } = mergedGrid();
    renderReviewMarkers(handle, 'sheet', {
      comments: [{ id: 'thread', range: 'A1:B1', sheetId: 'sheet', state: 'open', entries: [] }],
      suggestions: [
        {
          ...suggestion,
          changes: ['A1', 'B1'].map((address) => ({
            sheetId: 'sheet',
            address,
            before: '',
            after: 'new',
          })),
        },
      ],
    });
    expect(anchor.dataset.seComments).toBe('1');
    expect(anchor.dataset.seSuggestions).toBe('1');
    expect(anchor.title).toBe('1 open comment(s); Suggestion: Two cells');
  });
  it('restores the current review title after the host withdraws its tooltip', () => {
    const { handle, anchor } = mergedGrid();
    const comments = [
      { id: 'thread', range: 'A1', sheetId: 'sheet', state: 'open' as const, entries: [] },
    ];
    const publication = { inputKey: 'test', revision: 1 };
    const raw = [['visible']];
    renderReviewMarkers(handle, 'sheet', { comments });
    renderCalculatedCells(handle, raw, {
      raw,
      presentation: {
        sheetId: 'sheet',
        publication,
        cellPresentation: { ...publication, cells: { '["sheet",0,0]': { tooltip: 'Host title' } } },
      },
    });
    expect(anchor.title).toBe('Host title');
    renderCalculatedCells(handle, raw, { raw, presentation: { sheetId: 'sheet', publication } });
    expect(anchor.title).toBe('1 open comment(s)');
  });
  it('moves a covered-cell thread back to its own coordinate after unmerging', () => {
    const { handle, anchor, covered, records } = mergedGrid();
    const comments = [
      { id: 'thread', range: 'B1', sheetId: 'sheet', state: 'open' as const, entries: [] },
    ];
    renderReviewMarkers(handle, 'sheet', { comments, mergeCells: { A1: [2, 1] } });
    expect(anchor.dataset.seComments).toBe('1');
    anchor.removeAttribute('data-merged');
    covered.style.display = '';
    records[0][1].element = covered;
    renderReviewMarkers(handle, 'sheet', { comments });
    expect(anchor.dataset.seComments).toBeUndefined();
    expect(covered.dataset.seComments).toBe('1');
  });
  it('shows a structural suggestion on its named worksheet', () => {
    const { handle, anchor } = mergedGrid();
    const marks = {
      suggestions: [
        {
          ...suggestion,
          structure: {
            before: [],
            after: [],
            operation: {
              sheetId: 'first',
              change: { axis: 'row' as const, kind: 'insert' as const, index: 0, count: 1 },
            },
          },
        },
      ],
    };
    renderReviewMarkers(handle, 'first', marks);
    expect(anchor.dataset.seSuggestions).toBe('1');
    renderReviewMarkers(handle, 'second', marks);
    expect(anchor.dataset.seSuggestions).toBeUndefined();
  });
  it('keeps the anchor’s contributor separate from the covered cell', () => {
    const { handle, anchor, covered } = mergedGrid();
    const sheet = createWorkbook([['first', 'second']]).worksheets[0];
    sheet.cellProvenance = {
      A1: { actor: { id: 'first', name: 'First' }, source: 'ai', at: '2026-01-01' },
    };
    renderContributors(handle, sheet, { visible: true });
    expect(anchor.dataset.seAi).toBe('true');
    expect(covered.dataset.seContributor).toBe('unknown');
    renderContributors(handle, sheet, { visible: false });
    expect(anchor.dataset.seContributor).toBeUndefined();
    expect(covered.dataset.seContributor).toBeUndefined();
  });
});
