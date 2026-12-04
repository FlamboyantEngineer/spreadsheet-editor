import { assertNumericValue } from '../calculation/values.js';
import { assertCellFormat } from './cell-format.js';
import { isBoolean, isNumber, isObject, isString } from './decoding.js';
import type { ReviewActor, SpreadsheetComment, SpreadsheetSuggestion } from './review.js';
import { parseSpreadsheetAddress, parseSpreadsheetRange } from './spreadsheet-addressing.js';
import type { CellInput, Workbook, Worksheet } from './workbook.js';

/** Validates a structural suggestion's before or after worksheets as a workbook of their own. */
type SnapshotCheck = (snapshot: { schemaVersion: 1; worksheets: Worksheet[] }) => void;

type Thread = SpreadsheetComment;
type Post = Thread['entries'][number];
/** The review records a workbook carries. */
type ReviewData = Pick<Workbook, 'comments' | 'suggestions'>;
type Suggestion = SpreadsheetSuggestion;
type SuggestedCell = Suggestion['changes'][number];

const validId = (value: unknown): value is string => isString(value) && value.length > 0;
const validActor = (value: ReviewActor) =>
  value && isString(value.id) && value.id.length > 0 && isString(value.name);
const validInput = (value: unknown, maxCellLength: number): value is CellInput =>
  value === null ||
  isBoolean(value) ||
  (isString(value) && value.length <= maxCellLength) ||
  (isNumber(value) && Number.isFinite(value));
const validTime = (value: unknown): value is string =>
  isString(value) && Number.isFinite(Date.parse(value));
const unique = (ids: string[]) =>
  ids.every((id) => isString(id) && id.length > 0) && new Set(ids).size === ids.length;

/** A thread anchors to a range on a sheet, or to the whole workbook with neither. */
function invalidPlace(thread: Thread): boolean {
  if (thread.scope !== undefined && !['range', 'workbook'].includes(thread.scope)) return true;
  return thread.scope === 'workbook'
    ? thread.sheetId !== undefined || thread.range !== undefined
    : !isString(thread.sheetId) || !parseSpreadsheetRange(thread.range ?? '');
}

function invalidResolution(thread: Thread): boolean {
  const { decision } = thread;
  return (
    (thread.suggestion !== undefined && !validId(thread.suggestion)) ||
    (thread.resolvedBy !== undefined && !validId(thread.resolvedBy)) ||
    (thread.resolvedAt !== undefined && !validTime(thread.resolvedAt)) ||
    (decision !== undefined &&
      (!decision ||
        !['accept', 'reject'].includes(decision.decision) ||
        !validId(decision.suggestion) ||
        !validId(decision.by) ||
        !validTime(decision.at)))
  );
}

function invalidThread(thread: Thread): boolean {
  return (
    !thread ||
    !isString(thread.id) ||
    invalidPlace(thread) ||
    !['open', 'resolved'].includes(thread.state) ||
    !Array.isArray(thread.entries) ||
    !thread.entries.length ||
    thread.entries.length > 10_000 ||
    !unique(thread.entries.map((post) => post?.id)) ||
    invalidResolution(thread)
  );
}

const invalidPost = (post: Post) =>
  !post ||
  !isString(post.id) ||
  !validId(post.author) ||
  !isString(post.text) ||
  post.text.length > 50_000 ||
  !validTime(post.createdAt) ||
  (post.editedAt !== undefined && !validTime(post.editedAt));

const invalidReactions = ({ reactions }: Post) =>
  reactions !== undefined &&
  (!isObject(reactions) ||
    Array.isArray(reactions) ||
    Object.entries(reactions).some(
      ([emoji, users]) => !emoji || emoji.length > 128 || !Array.isArray(users) || !unique(users),
    ));

function checkComments(workbook: ReviewData) {
  if (workbook.comments !== undefined && !Array.isArray(workbook.comments))
    throw new TypeError('Invalid comments.');
  const comments = workbook.comments ?? [];
  if (comments.length > 10_000 || !unique(comments.map((thread) => thread?.id)))
    throw new TypeError('Invalid comment ids or count.');
  for (const thread of comments) {
    if (invalidThread(thread)) throw new TypeError('Invalid comment thread.');
    if (thread.entries.some(invalidPost)) throw new TypeError('Invalid comment entry.');
    if (thread.entries.some(invalidReactions)) throw new TypeError('Invalid comment reactions.');
  }
}

function invalidSuggestionMetadata(suggestion: Suggestion): boolean {
  return (
    (suggestion.withdrawalLocked !== undefined && suggestion.withdrawalLocked !== true) ||
    !validActor(suggestion.author) ||
    !validTime(suggestion.createdAt) ||
    (suggestion.decidedAt !== undefined && !validTime(suggestion.decidedAt)) ||
    (suggestion.decidedBy !== undefined && !validActor(suggestion.decidedBy)) ||
    (suggestion.updatedAt !== undefined && !validTime(suggestion.updatedAt)) ||
    (suggestion.commentThreadId !== undefined &&
      (!isString(suggestion.commentThreadId) || !suggestion.commentThreadId))
  );
}

const invalidSuggestion = (suggestion: Suggestion) =>
  !suggestion ||
  !isString(suggestion.id) ||
  invalidSuggestionMetadata(suggestion) ||
  !['pending', 'accepted', 'rejected'].includes(suggestion.status) ||
  !isString(suggestion.summary) ||
  !Array.isArray(suggestion.changes) ||
  suggestion.changes.length > 50_000;

const invalidCell = (change: SuggestedCell, maxCellLength: number) =>
  !change ||
  !isString(change.sheetId) ||
  !parseSpreadsheetAddress(change.address) ||
  !validInput(change.before, maxCellLength) ||
  !validInput(change.after, maxCellLength) ||
  (change.beforeStyle !== undefined && !isString(change.beforeStyle)) ||
  (change.afterStyle !== undefined && !isString(change.afterStyle));

/** Canonical inputs must be valid numbers that override no formula. */
function checkInputValues(change: SuggestedCell, maxIntegerDigits: number) {
  for (const field of ['beforeInputValue', 'afterInputValue'] as const) {
    if (change[field] === undefined) continue;
    assertNumericValue(change[field], maxIntegerDigits);
    const input = field === 'beforeInputValue' ? change.before : change.after;
    if (isString(input) && input.trimStart().startsWith('='))
      throw new TypeError('A suggested canonical input cannot override a formula.');
  }
}

function checkFormats(change: SuggestedCell) {
  for (const field of ['beforeFormat', 'afterFormat'] as const)
    if (change[field] !== undefined) assertCellFormat(change[field]);
}

function checkStructure(
  structure: NonNullable<Suggestion['structure']>,
  assertSnapshot: SnapshotCheck,
) {
  assertSnapshot({ schemaVersion: 1, worksheets: structure.before });
  assertSnapshot({ schemaVersion: 1, worksheets: structure.after });
  const { operation } = structure;
  if (!operation) return;
  const { change } = operation;
  if (
    !isString(operation.sheetId) ||
    !change ||
    !['row', 'column'].includes(change.axis) ||
    !['insert', 'delete'].includes(change.kind) ||
    !Number.isSafeInteger(change.index) ||
    change.index < 0 ||
    !Number.isSafeInteger(change.count) ||
    change.count < 1
  )
    throw new TypeError('Invalid suggested structure operation.');
}

/** The separate text and numeric limits a suggested cell must respect. */
interface ReviewLimits {
  maxCellLength: number;
  maxIntegerDigits: number;
}

function checkSuggestions(
  workbook: ReviewData,
  assertSnapshot: SnapshotCheck,
  limits: ReviewLimits,
) {
  if (workbook.suggestions !== undefined && !Array.isArray(workbook.suggestions))
    throw new TypeError('Invalid suggestions.');
  const suggestions = workbook.suggestions ?? [];
  if (suggestions.length > 10_000 || !unique(suggestions.map((item) => item?.id)))
    throw new TypeError('Invalid suggestion ids or count.');
  for (const suggestion of suggestions) {
    if (invalidSuggestion(suggestion)) throw new TypeError('Invalid suggestion.');
    for (const change of suggestion.changes) {
      if (invalidCell(change, limits.maxCellLength)) throw new TypeError('Invalid suggested cell.');
      checkInputValues(change, limits.maxIntegerDigits);
      checkFormats(change);
    }
    if (suggestion.structure) checkStructure(suggestion.structure, assertSnapshot);
  }
}

/** Validates comments and suggestions; structural snapshots go through `assertSnapshot`. */
export function checkReviewData(
  workbook: ReviewData,
  assertSnapshot: SnapshotCheck,
  limits: ReviewLimits,
): void {
  checkComments(workbook);
  checkSuggestions(workbook, assertSnapshot, limits);
}
