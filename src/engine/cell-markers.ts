import type { CellSelection } from '../model/editing.js';
import type { SpreadsheetComment, SpreadsheetSuggestion } from '../model/review.js';
import {
  formatSpreadsheetAddress,
  parseSpreadsheetRange,
} from '../model/spreadsheet-addressing.js';
import type { Worksheet } from '../model/workbook.js';
import { collaboratorColorIndex } from './collaborator-color.js';
import { gridCellAt, gridDataCellAt, gridWorksheet } from './grid-cell.js';
import type {
  JSpreadsheetHostHandle,
  JSpreadsheetWorksheetInstance,
} from './jspreadsheet-types.js';

/** The review items a grid marks. */
interface ReviewMarks {
  mergeCells?: Worksheet['mergeCells'];
  comments?: SpreadsheetComment[] | undefined;
  suggestions?: SpreadsheetSuggestion[] | undefined;
}
/** Whether contributor colours show, and the cell being edited, which is skipped. */
interface ContributorPaint {
  visible: boolean;
  editing?: CellSelection | undefined;
}

/** Cells marked for each grid, and what they were marked from. */
const reviewMarkers = new WeakMap<
  JSpreadsheetHostHandle,
  { inputs: readonly unknown[]; cells: HTMLElement[] }
>();

const reviewTitles = new WeakMap<HTMLElement, string>();

/** Restore the marker’s title when a host tooltip stops taking precedence. */
export function restoreReviewTitle(cell: HTMLElement) {
  const title = reviewTitles.get(cell);
  if (title) cell.title = title;
  else cell.removeAttribute('title');
}

function setReviewTitle(cell: HTMLElement, title: string) {
  reviewTitles.set(cell, title);
  cell.title = title;
}

function unmark(cells: HTMLElement[]) {
  for (const cell of cells) {
    delete cell.dataset.seComments;
    delete cell.dataset.seSuggestions;
    reviewTitles.delete(cell);
    cell.removeAttribute('title');
  }
}

const markedThread = (thread: SpreadsheetComment, sheetId: string) =>
  thread.sheetId === sheetId &&
  thread.state !== 'resolved' &&
  !thread.orphaned &&
  !thread.suggestion;

/** Counts an open thread on every cell of its range that the engine has. */
function markThread(
  worksheet: JSpreadsheetWorksheetInstance,
  range: string,
  marked: Set<HTMLElement>,
) {
  const bounds = parseSpreadsheetRange(range);
  if (!bounds) return;
  const counted = new Set<HTMLElement>();
  const lastRow = Math.min(bounds.end.y, (worksheet.records?.length ?? 0) - 1);
  for (let y = bounds.start.y; y <= lastRow; y++) {
    const lastColumn = Math.min(bounds.end.x, (worksheet.records?.[y]?.length ?? 0) - 1);
    for (let x = bounds.start.x; x <= lastColumn; x++) {
      const cell = gridCellAt(worksheet, x, y);
      if (!cell || counted.has(cell)) continue;
      counted.add(cell);
      cell.dataset.seComments = String(Number(cell.dataset.seComments ?? 0) + 1);
      setReviewTitle(cell, `${cell.dataset.seComments} open comment(s)`);
      marked.add(cell);
    }
  }
}

/** Counts a pending suggestion on each cell it changes; a structural one marks A1. */
function markSuggestion(
  worksheet: JSpreadsheetWorksheetInstance,
  { suggestion, sheetId }: { suggestion: SpreadsheetSuggestion; sheetId: string },
  marked: Set<HTMLElement>,
) {
  const addresses = suggestion.changes
    .filter((change) => change.sheetId === sheetId)
    .map((change) => change.address);
  const structure = suggestion.structure;
  if (structure && (!structure.operation || structure.operation.sheetId === sheetId))
    addresses.push('A1');
  const counted = new Set<HTMLElement>();
  for (const address of addresses) {
    const range = parseSpreadsheetRange(address),
      cell = range && gridCellAt(worksheet, range.start.x, range.start.y);
    if (!cell || counted.has(cell)) continue;
    counted.add(cell);
    cell.dataset.seSuggestions = String(Number(cell.dataset.seSuggestions ?? 0) + 1);
    setReviewTitle(
      cell,
      [reviewTitles.get(cell), `Suggestion: ${suggestion.summary}`].filter(Boolean).join('; '),
    );
    marked.add(cell);
  }
}

/** Marks every open thread and pending suggestion of the sheet, returning the marked cells. */
function markReview(
  worksheet: JSpreadsheetWorksheetInstance,
  sheetId: string,
  { comments, suggestions }: Pick<ReviewMarks, 'comments' | 'suggestions'>,
): Set<HTMLElement> {
  const marked = new Set<HTMLElement>();
  for (const thread of comments ?? [])
    if (markedThread(thread, sheetId)) markThread(worksheet, thread.range ?? '', marked);
  for (const suggestion of suggestions ?? [])
    if (suggestion.status === 'pending' && !suggestion.outdated)
      markSuggestion(worksheet, { suggestion, sheetId }, marked);
  return marked;
}

const noComments: SpreadsheetComment[] = [];
const noSuggestions: SpreadsheetSuggestion[] = [];

/** Mark cells with open comments and pending suggestions. Returns false when nothing
 * changed: the same inputs on the same cells are left as they are.
 */
export function renderReviewMarkers(
  handle: JSpreadsheetHostHandle,
  sheetId: string,
  marks: ReviewMarks,
): boolean {
  const worksheet = gridWorksheet(handle);
  if (!worksheet) return false;
  const comments = marks.comments ?? noComments,
    suggestions = marks.suggestions ?? noSuggestions;
  const inputs = [sheetId, comments, suggestions, worksheet.records, marks.mergeCells];
  const previous = reviewMarkers.get(handle);
  if (previous?.inputs.every((input, index) => Object.is(input, inputs[index]))) return false;
  unmark(previous?.cells ?? []);
  const marked = markReview(worksheet, sheetId, { comments, suggestions });
  reviewMarkers.set(handle, { inputs, cells: [...marked] });
  return (previous?.cells.length ?? 0) > 0 || marked.size > 0;
}

/** What each grid's contributor colours were last painted from. */
const paintedContributors = new WeakMap<JSpreadsheetHostHandle, readonly unknown[]>();

function contributorInputs(
  worksheet: JSpreadsheetWorksheetInstance,
  sheet: Worksheet,
  { visible, editing }: ContributorPaint,
): unknown[] {
  const records = worksheet.records ?? [];
  return [
    visible,
    visible ? sheet.cellProvenance : undefined,
    visible ? editing?.x1 : undefined,
    visible ? editing?.y1 : undefined,
    // The cell being edited is skipped; the engine rewrites it when its editor closes.
    visible ? (worksheet as { edition?: unknown[] }).edition?.[0] : undefined,
    records.length,
    records[0]?.length,
    records[0]?.[0]?.element,
    records[records.length - 1]?.[0]?.element,
  ];
}

function paintContributor(
  cell: HTMLElement,
  { sheet, x, y }: { sheet: Worksheet; x: number; y: number },
  { visible, editing }: ContributorPaint,
) {
  delete cell.dataset.seContributor;
  delete cell.dataset.seAi;
  if (
    !visible ||
    cell.classList.contains('editor') ||
    (editing && x === editing.x1 && y === editing.y1)
  )
    return;
  const entry = sheet.cellProvenance?.[formatSpreadsheetAddress(x, y)];
  cell.dataset.seContributor = entry ? String(collaboratorColorIndex(entry.actor.id)) : 'unknown';
  if (entry?.source === 'ai') cell.dataset.seAi = 'true';
}

function paintContributors(
  worksheet: JSpreadsheetWorksheetInstance,
  sheet: Worksheet,
  paint: ContributorPaint,
) {
  const records = worksheet.records ?? [];
  for (let y = 0; y < records.length; y++) {
    const row = records[y] ?? [];
    for (let x = 0; x < row.length; x++) {
      const cell = gridDataCellAt(worksheet, x, y);
      if (cell instanceof HTMLElement) paintContributor(cell, { sheet, x, y }, paint);
    }
  }
}

/** Contributor colours are presentation attributes, never authored cell styles. Repaints
 * only when the provenance, the edited cell, the visibility or the engine's cells change.
 */
export function renderContributors(
  handle: JSpreadsheetHostHandle,
  sheet: Worksheet,
  paint: ContributorPaint,
): void {
  const worksheet = gridWorksheet(handle);
  if (!worksheet?.records) return;
  const previous = paintedContributors.get(handle);
  // Until a visible pass paints contributor attributes, there is nothing to clear.
  if (!paint.visible && !previous?.[0]) return;
  const inputs = contributorInputs(worksheet, sheet, paint);
  if (previous?.every((input, index) => Object.is(input, inputs[index]))) return;
  paintedContributors.set(handle, inputs);
  paintContributors(worksheet, sheet, paint);
}
