# Host model

## SE-HOST-MODEL-1 - Canonical authored values and logical identities

### SE-HOST-MODEL-1.1 - Canonical authored values and logical identities

Version-1 worksheets optionally carry `inputValues`, `rowIds` and `columnIds`. Canonical inputs are validated rational/quantity values attached to existing nonformula authored cells. Each numerator and denominator is bounded by `WorkbookLimits.maxIntegerDigits`, independently of `maxCellLength`. The bound is never below 10,000 digits; a lower calculation budget turns an oversized input into a `#LIMIT!` cell rather than rejecting the workbook. Their primitive `data` remains the edit representation, including text in a different input unit. Replacement and clearing discard the canonical override; formatting preserves it. JSON, internal clipboard, structure, review baselines, snapshots and live document insertion retain canonical values. Adding, replacing or clearing a canonical input credits its contributor even when the displayed edit text is unchanged. Metadata addresses count once toward the total workbook cell budget, including on worksheets with no data rows.

Line identity lists, when supplied, contain unique nonempty bounded strings and cover the effective logical extent. `worksheetExtent(sheet, workbook?)` includes data, explicit minimum dimensions, geometry, styles, formats, canonical inputs, provenance, merges and available review anchors. Structural changes update the saved extent even when the affected final line is blank. Insertions receive explicit generated IDs; deletion removes only affected IDs and retains at least one line. `materializeWorksheetExtent` gives editor commands their initial 26-by-100 viewport without forcing every headless model to allocate a blank matrix; when that padding would take the sheet past the cell limit (a tall, narrow sheet such as 10,000 by 20), the command works on the logical extent instead. Hosts supply `WorkbookIdFactory` for deterministic entity generation.

A bounded edit can address any row within the workbook limits. Deleting columns caps the frozen column count at the new width. Both structural APIs validate the complete requested span before retaining the final line of a worksheet.

Formatting, borders, merges, and comment anchors reject edits that would exceed the workbook limits. Formatting, borders, merges, resizing, and comment anchors also extend line identities when they reach beyond the saved extent. An editor worksheet created from an identified worksheet begins with identities for those same axes.

Default row, column, sheet and transaction IDs are random version-four UUIDs. The default also works on ordinary HTTP pages where Web Crypto supplies random bytes but omits the UUID convenience method.

Implementation: `src/model/workbook.ts`, `src/model/extent.ts`, `src/model/structure.ts`, `src/model/editing.ts`.

Verification: `src/model/host-model.test.ts` (SE-HOST-MODEL-1.1), `src/model/structure.test.ts`.

## SE-HOST-MODEL-2 - Semantic command records

### SE-HOST-MODEL-2.1 - Semantic command records

`WorkbookChangeContext` records a transaction ID, source, detached baseline and ordered `WorkbookOperation` list. Operations explicitly identify cells, lines, sheet addition/deletion/rename/order, geometry, merges, annotations and deliberate import/new/reset replacement. A line operation comes from its structural command, including when two blank matrices are identical; it is never inferred from cell differences. Insert/delete records carry line IDs and surviving neighbors. Cell records carry authored value, canonical input, style, format and contributor provenance, with stable line IDs when available. Rewritten cross-sheet references and annotation anchors belong to the same command result. Removed authored cells and sparse geometry remain available to `invertWorkbookOperations` for standalone undo.

`collectCellOperations` visits authored or metadata coordinates, or a caller-supplied bounded target set. It does not construct an implicit grid of blank cells. `changeWorkbookStructureWithOperations` and `writeCellsWithOperations` return the workbook and its command records together. The editor owns publication and rollback, and the host owns collaboration preflight and durable storage.

Reordering the keys of a cell’s JSON metadata produces no cell operation. Growth from an ordinary edit records extent-only identity changes without moving formulas or setting minimum dimensions. Explicit structure commands carry any viewport and identity preparation needed to replay them. Sparse cell changes preserve blank slots, row lengths, and optional map presence in the same coordinate frame. Legacy suggestions with recorded structure commands keep their line operations on acceptance. Transaction preflight recognizes leading whitespace before formulas and compares merge coverage on deleted lines. Contiguous line deletions replay as one span. An inverse undoes a compound transaction in reverse command order. Each line command restores its own formula and annotation references in its original coordinates. Inverting those undo records reproduces the forward edit, including after JSON transport. If a concurrent deletion leaves only lines the incoming command would delete, the operation rejects atomically. Different concurrently added canonical numeric overrides conflict as whole values, including their numeric provenance. A transaction may delete lines in a worksheet it just added. Deleting a worksheet requires a fresh baseline if someone updated a formatting or canonical-value proposal that refers to it.

A cell's displayed input and canonical numeric override form one authored value. Concurrent incompatible changes to either part conflict. An independent presentation edit can still rebase onto the new value.

A structural change preserves the exact text of a formula when none of its reference coordinates moves. A column edit outside a formula's references therefore emits no case-only cell patch.

Implementation: `src/model/operations.ts`.

Verification: `src/model/host-model.test.ts` and `src/model/operation-roundtrip.test.ts` (SE-HOST-MODEL-2.1).

## SE-HOST-MODEL-3 - Authored clipboard blocks

### SE-HOST-MODEL-3.1 - Authored clipboard blocks

Internal copy snapshots primitive expressions and supported style, format, canonical input and contributor provenance. A copied block tiles a destination only when both destination dimensions are exact multiples of the source. Smaller and nonmultiple destinations receive one complete block from their top-left. Every copied formula translates against its original source coordinates, preserving absolute axes. Copy, structural edits and worksheet renaming recognize numeric arcminute and arcsecond suffixes, so a quote used as a unit leaves subsequent cell references visible. A cut moves its block once, clears the source atomically and rejects a stale source before mutation. Source row and column identities must match when both are complete. Otherwise, the whole source worksheet must still match the snapshot. JSON object key order is immaterial to both comparisons. Delimited text serialization preserves a final single-cell blank row when the block is read back. A trailing line terminator consumes no cell from the clipboard budget. Foreign delimited text is bounded by transport, cell count, column count and field length limits before workbook mutation.

A host-supplied copy block can span the full paste budget in one column.

Implementation: `src/model/clipboard.ts`, `src/model/editing.ts`.

Verification: `src/model/host-model.test.ts` (SE-HOST-MODEL-3.1, SE-HOST-MODEL-2.1), `src/model/clipboard.test.ts`.
