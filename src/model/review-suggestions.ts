import { changedAddresses } from './cell-operations.js';
import type { WorkbookIdFactory } from './extent.js';
import { equal } from './operation-delta.js';
import { annotationOperation, type WorkbookOperation } from './operations.js';
import { checkPendingTargets } from './pending-suggestions.js';
import { retainProposalWithdrawalLocks } from './proposal-withdrawal.js';
import { requireDefined } from './require-defined.js';
import type { ReviewStamp, SpreadsheetSuggestion, SuggestedCellChange } from './review.js';
import { acceptSuggestion, recordProvenance, writeSuggestedCell } from './review-acceptance.js';
import { parseSpreadsheetAddress } from './spreadsheet-addressing.js';
import type { StructureChange } from './structure.js';
import { linkedThread, openSuggestionThread } from './suggestion-discussion.js';
export { deleteSuggestion, replyToSuggestion } from './suggestion-discussion.js';
import { assertWorkbook, copyWorkbook, type Workbook, type Worksheet } from './workbook.js';

type Point = { x: number; y: number };

/** What a review edit proposes: the workbook it would leave, and the line command, if any. */
export interface WorkbookProposal {
  proposed: Workbook;
  summary: string;
  operation?: { sheetId: string; change: StructureChange } | undefined;
}
/** A reviewer's decision on one pending suggestion. */
export interface SuggestionDecision {
  id: string;
  decision: 'accepted' | 'rejected';
  idFactory?: WorkbookIdFactory | undefined;
}

function structureOf(sheets: Worksheet[]) {
  return sheets.map((sheet) => {
    const structure = { ...sheet };
    delete structure.style;
    delete structure.formats;
    delete structure.cellProvenance;
    delete structure.inputValues;
    delete structure.rowIds;
    delete structure.columnIds;
    delete (structure as Partial<Worksheet>).data;
    return structure;
  });
}

const sameLines = (before: string[] | undefined, after: string[] | undefined) =>
  before === undefined ? after === undefined : before.every((id, index) => after?.[index] === id);

function changedIdentities(previous: Worksheet[], next: Worksheet[]): boolean {
  return previous.some((sheet, index) => {
    const candidate = next[index];
    return (
      !candidate ||
      !sameLines(sheet.rowIds, candidate.rowIds) ||
      !sameLines(sheet.columnIds, candidate.columnIds)
    );
  });
}

/** Keep the discussion's original cell order: styles, formats, overrides, then new and removed data. */
function suggestedAddresses(sheet: Worksheet, after: Worksheet): Set<string> {
  const changed = changedAddresses(sheet, after);
  if (changed.size < 2) return changed;
  const addresses = new Set<string>();
  for (const map of [
    sheet.style,
    after.style,
    sheet.formats,
    after.formats,
    sheet.inputValues,
    after.inputValues,
  ])
    for (const address of Object.keys(map ?? {}))
      if (changed.delete(address)) addresses.add(address);
  const removed: string[] = [];
  for (const address of changed) {
    const { x, y } = requireDefined(parseSpreadsheetAddress(address));
    if (x < (after.data[y]?.length ?? 0)) addresses.add(address);
    else removed.push(address);
  }
  for (const address of removed) addresses.add(address);
  return addresses;
}

const cellSide = (sheet: Worksheet, address: string, { x, y }: Point) => ({
  value: sheet.data[y]?.[x] ?? null,
  style: sheet.style?.[address],
  format: sheet.formats?.[address],
  inputValue: sheet.inputValues?.[address],
});

function suggestedChange(
  sheet: Worksheet,
  after: Worksheet,
  address: string,
): SuggestedCellChange | undefined {
  const position = parseSpreadsheetAddress(address);
  if (!position) return undefined;
  const old = cellSide(sheet, address, position),
    next = cellSide(after, address, position);
  if (
    old.value === next.value &&
    old.style === next.style &&
    equal(old.format, next.format) &&
    equal(old.inputValue, next.inputValue)
  )
    return undefined;
  return {
    sheetId: sheet.id,
    address,
    before: old.value,
    after: next.value,
    beforeStyle: old.style,
    afterStyle: next.style,
    beforeFormat: old.format,
    afterFormat: next.format,
    beforeInputValue: old.inputValue,
    afterInputValue: next.inputValue,
  };
}

/** The cell changes between two workbooks of the same structure. */
const cellChanges = (workbook: Workbook, candidate: Workbook): SuggestedCellChange[] =>
  workbook.worksheets.flatMap((sheet, sheetIndex) => {
    const after = candidate.worksheets[sheetIndex];
    return [...suggestedAddresses(sheet, after)].flatMap(
      (address) => suggestedChange(sheet, after, address) ?? [],
    );
  });

/** A review edit records a proposal; canonical data does not change until acceptance. */
export function proposeWorkbookChange(
  workbook: Workbook,
  { proposed, summary, operation }: WorkbookProposal,
  stamp: ReviewStamp,
): Workbook {
  const next = copyWorkbook(workbook),
    candidate = copyWorkbook(proposed);
  const structural =
    operation !== undefined ||
    !equal(structureOf(workbook.worksheets), structureOf(candidate.worksheets)) ||
    changedIdentities(workbook.worksheets, candidate.worksheets);
  const changes = structural ? [] : cellChanges(workbook, candidate);
  if (!structural && !changes.length) return workbook;
  checkPendingTargets(workbook, changes);
  const suggestion: SpreadsheetSuggestion = {
    id: stamp.id,
    author: { ...stamp.actor },
    createdAt: stamp.time,
    status: 'pending',
    commentThreadId: stamp.id + '-thread',
    changes,
    summary,
  };
  if (structural)
    suggestion.structure = {
      before: structuredClone(workbook.worksheets),
      after: candidate.worksheets,
      operation: structuredClone(operation),
    };
  next.suggestions = [...(next.suggestions ?? []), suggestion];
  openSuggestionThread(next, changes, { summary, stamp });
  if (!structural)
    next.worksheets.forEach((sheet, index) => {
      if (sheet.rowIds) sheet.rowIds = candidate.worksheets[index].rowIds;
      if (sheet.columnIds) sheet.columnIds = candidate.worksheets[index].columnIds;
    });
  assertWorkbook(next);
  return next;
}

export function decideSuggestion(
  workbook: Workbook,
  decision: SuggestionDecision,
  stamp: ReviewStamp,
): Workbook {
  return decideSuggestionWithOperations(workbook, decision, stamp).workbook;
}

/** Legacy line proposals retain the operations that move cells and annotation anchors. */
export function decideSuggestionWithOperations(
  workbook: Workbook,
  { id, decision, idFactory }: SuggestionDecision,
  stamp: ReviewStamp,
): { workbook: Workbook; operations?: WorkbookOperation[] } {
  let next = copyWorkbook(workbook),
    suggestion = next.suggestions?.find((item) => item.id === id);
  if (!suggestion || suggestion.status !== 'pending')
    throw new Error('Suggestion is no longer pending.');
  const hasStructure = !!suggestion.structure;
  let operations: WorkbookOperation[] | undefined;
  let movedAnnotations: Workbook | undefined;
  if (decision === 'accepted') {
    const result = acceptSuggestion(next, suggestion, idFactory);
    next = result.workbook;
    operations = result.operations;
    if (operations)
      movedAnnotations = {
        ...next,
        ...structuredClone({ comments: next.comments, suggestions: next.suggestions }),
      };
    suggestion = requireDefined(requireDefined(next.suggestions).find((item) => item.id === id));
    recordProvenance(next, suggestion);
  }
  const linked = linkedThread(next, suggestion);
  if (linked) {
    linked.state = 'resolved';
    linked.resolvedBy = stamp.actor.id;
    linked.resolvedAt = stamp.time;
    linked.decision = {
      decision: decision === 'accepted' ? 'accept' : 'reject',
      suggestion: suggestion.id,
      by: stamp.actor.id,
      at: stamp.time,
    };
  }
  suggestion.status = decision;
  suggestion.decidedBy = { ...stamp.actor };
  suggestion.decidedAt = stamp.time;
  next = retainProposalWithdrawalLocks(workbook, next);
  assertWorkbook(next);
  if (operations && movedAnnotations) operations.push(annotationOperation(movedAnnotations, next));
  else if (decision === 'accepted' && hasStructure)
    operations = [
      {
        kind: 'replace',
        reason: 'suggestion',
        before: copyWorkbook(workbook),
        after: copyWorkbook(next),
      },
    ];
  return operations ? { workbook: next, operations } : { workbook: next };
}

function previewCell(next: Workbook, change: SuggestedCellChange) {
  const sheet = next.worksheets.find((sheet) => sheet.id === change.sheetId);
  if (sheet && parseSpreadsheetAddress(change.address)) writeSuggestedCell(sheet, change);
}

/** A reviewer's local display is independent of the canonical workbook and other reviewers. */
export function previewSuggestions(workbook: Workbook, actorId: string): Workbook {
  const own = workbook.suggestions?.filter(
    (item) =>
      item.status === 'pending' && !item.outdated && !item.structure && item.author.id === actorId,
  );
  if (!own?.length) return workbook;
  const next = copyWorkbook(workbook);
  for (const item of own) for (const change of item.changes) previewCell(next, change);
  return next;
}
