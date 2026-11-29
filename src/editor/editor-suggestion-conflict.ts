import { findPendingSuggestion, PendingSuggestionConflict } from '../model/pending-suggestions.js';
import type { CellTargets } from './edit-targets.js';
import type { EditorCore } from './editor-core.js';

/** Keep attempted edits in place and show the discussion that already owns the cell. */
export function showSuggestionConflict(core: EditorCore, conflict: PendingSuggestionConflict) {
  core.focusSuggestion(conflict.suggestionId);
  core.warn(conflict.message);
}

/** An explicit edit may restore the canonical value, leaving no value diff for the model to see. */
export function proposalConflict(core: EditorCore, targets: CellTargets | undefined) {
  if (!core.canSuggest || !targets?.size || !core.workbook.suggestions?.length) return null;
  const bySheet = new Map([...targets].map(([id, cells]) => [id, new Set(cells)]));
  const overlap = findPendingSuggestion(core.workbook, bySheet);
  return overlap ? new PendingSuggestionConflict(overlap) : null;
}
