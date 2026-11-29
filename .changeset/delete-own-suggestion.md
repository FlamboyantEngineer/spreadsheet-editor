---
'@flamboyantengineer/spreadsheet-editor': minor
---

The reviewer who made a pending suggestion can delete it from the "More actions" menu of its card and of its discussion. Deleting removes the suggestion and its discussion and frees its cells; Undo brings them back. Adds `deleteSuggestion(workbook, id, actorId)` and `WorkbookChangeContext.deletedSuggestion`, which a transaction sets to delete a pending suggestion on purpose; `applyWorkbookTransaction` still refuses any other removal of a pending suggestion.
