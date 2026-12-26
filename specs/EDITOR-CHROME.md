# Editor chrome

## SE-CHROME-1 - Full reusable shell

### SE-CHROME-1.1 - Full reusable shell

The editor shall provide File, Edit, Insert, Format, View and Review menus; a scrolling formatting toolbar; an address/formula bar with function completions; worksheet tabs; a find/replace bar; docked Properties, History, Comments and Suggestions panes; accessible selection count/sum/average; and sheet-bar zoom controls. Generic controls use `@flamboyantengineer/ui-components`. The host styles documented hooks; grid zoom is engine presentation geometry, independent of chrome layout.

Formatting shall support bold, italic, strikethrough, font family/size, text/fill colors, numeric formats and decimal places, horizontal/vertical alignment, borders, wrapping and merge/unmerge. Toggling strikethrough preserves the other text decorations of each selected cell. Numeric formats round only display text, preserving exact rational calculations. Formatting and borders write one style spelling (`key: value` pairs joined by `; `), so the same cell state stores the same text; a cell whose last style property is removed has no style entry, and an unstyled range keeps its extent. Undo/redo includes formatting and review state. A frozen-column setting and display toggles expose grid integration without adding application services. When a property occurs twice, its final declaration establishes its position relative to the other properties, including shorthand and side-specific borders.

History controls and keyboard shortcuts follow host-delegated undo/redo capabilities when configured. The Properties panel shows authored row and column counts for every valid worksheet size. Properties follow accepted workbook-title changes until a local title draft is entered; rejected updates retain that draft and report an error. Notices and historical messages compose the public Banner and InlineError controls, retaining the editor's `se-*` root hooks. Danger messages are assertive alerts; nonblocking warnings and historical notices are polite statuses.

Authoring writes canonical data; Reviewing stages cell/format proposals and privately previews the local reviewer’s pending values; Reading refuses mutation. Host capabilities (SE-ADAPTERS-2.3) independently gate editing, commenting, proposing and deciding suggestions in controls, commands and native engine callbacks; with none of them the editor stays in Reading. Optional host callbacks expose Save and Refresh; extra host panes extend the built-in panel set. Save errors are visible and edits made during a save remain dirty. With a version store, the History pane lists, saves, names, opens and restores saved versions, and an opened version is shown read-only in place of the workbook (SE-ADAPTERS-5.1).

Implementation: `src/model/cell-styles.ts`, `src/editor/toggle-style.ts`, `src/editor/contracts.ts`, `src/editor/editor-toolbar.tsx`, `src/editor/editor-menus.ts`, `src/editor/spreadsheet-editor.tsx`, `src/editor/use-editor.ts`, `src/calculation/cell-format.ts`.

Verification: `e2e/full-editor.spec.ts` (SE-CHROME-1.1, SE-REVIEW-5.1), `src/calculation/cell-format.test.ts`, `src/model/editing.test.ts`, `src/editor/use-editor.test.ts`, existing browser editor tests.

## SE-CHROME-2 - Worksheet and structural commands

### SE-CHROME-2.1 - Worksheet and structural commands

Worksheet actions shall add, duplicate, rename, reorder and delete sheets, retaining at least one. Row/column commands shall insert before/after and delete selections, move authored formatting and merge spans, rewrite qualified/unqualified and absolute formula references across worksheets, and retain quoted literals and scientific numeric text unchanged. Unquoted sheet names in formulas may use letters and digits of any script (for example `=Données!A2`). Every command compares sheet names the same way: case-insensitive with spaces collapsed. Renaming a sheet rewrites its references in cells and in pending suggestions, and the result is validated. A command given an unknown worksheet id throws `RangeError('Unknown worksheet.')`. Rewriting references is linear in the formula length. References to deleted cells/sheets become `#REF!`; partially deleted ranges shrink. Comment anchors move with cells; wholly deleted anchors become orphaned. Affected suggestions become outdated instead of applying to another cell. Imports accept CSV or the versioned workbook JSON; exports expose the complete workbook JSON. Adding, inserting or duplicating a worksheet remembers the previous worksheet’s selection and scroll. Deleting the active worksheet restores its neighbour’s saved view. A pending confirmation for a merged range expires when the acting user changes. If the host removes the active sheet and shrinks the surviving sheet, restoration validates its saved selection against the new grid bounds.

Implementation: `src/model/structure.ts`, `src/model/editing.ts`, `src/editor/editor-menus.ts`.

Verification: `src/model/structure.test.ts`, `src/model/editing.test.ts`, `src/editor/editor-workspace.test.tsx`, `e2e/full-editor.spec.ts` (SE-CHROME-8.1, SE-CHROME-2.1).

## SE-CHROME-3 - Search and keyboard ownership

### SE-CHROME-3.1 - Search and keyboard ownership

Find/replace shall search raw values/formulas and current formatted result text across worksheets, deduplicate cells, navigate to matches and replace authored matches one/all through the normal author/review mutation path. Result-only matches are navigable and never replace formulas. Pending or stale result text is excluded. Find and Replace match literal substrings using Unicode simple case folding. For example, `s` matches `ſ`, `σ` matches `ς`, and `i` does not match `İ`. Query punctuation and replacement text such as `$&` are literal. Typed search/comment/dialog content must never reach the vendor grid's document keyboard handler. Each instance owns its selection, menus and panels. Clipboard text preserves numeric strings and quoting; a host may supply clipboard adapters.

The first Previous command selects the last match. Changing the query resets its active result, and navigation advances only after a protected draft successfully commits. Replace is disabled for result-only targets; Replace all is disabled when no authored match can change. Copying while results are pending or unavailable uses authored inputs for those cells rather than blank or stale displayed values.

Find computes matches only while open and enabled. Reopening restores the query and searches the current workbook and results. Replacement applies to the authored text after accounting for a protected draft. Identical replacement leaves the cell type and canonical input intact. A replacement with no changed targets leaves the draft and history as they were. A reviewer’s Find includes the raw formulas in their private proposal preview, including cells outside the authored data. Trying to replace a pending proposal opens its discussion.

Grid keyboard commands follow focus, including when focus moves to a host control or returns from a menu. Tab moves between the grid and adjacent controls outside cell editing. The active selection has an accessible announcement. The Find shortcut focuses the query, and closing Find returns focus to the grid.

Grid clipboard shortcuts use the browser's copy, cut and paste events unless a host supplies a clipboard adapter. Plain text is interoperable. A structured paste that retains formulas and formats, including a cut that clears its source, requires the current clipboard data to identify the corresponding editor copy. Matching displayed text alone is insufficient. Malformed clipboard text is reported through the editor notice. Pending paste retains its original destination and rechecks the reader, access and edit locks before writing it. A newer edit at that destination stays open. The current host change callback receives a successful paste. Copy includes the selected cell’s visible formula-bar or grid draft. If the draft changes during a delayed Cut, the editor keeps its source cells.

Implementation: `src/editor/use-editor.ts`, `src/engine/workbook-grid.tsx`, `src/model/editing.ts`.

Verification: `e2e/full-editor.spec.ts` (SE-CHROME-3.1, SE-REVIEW-2.1), `e2e/host-integration.spec.ts`, `e2e/grid-input.spec.ts`, `src/editor/editor-clipboard.test.tsx`, `src/editor/editor-search.test.tsx`, `src/model/structure.test.ts`.

## SE-CHROME-4 - Interaction parity

### SE-CHROME-4.1 - Interaction parity

`chrome` selects minimal, embedded or full controls. The full preset remains the default. Feature flags and host panels support templates and application embedding without platform services. The formula row composes public Cluster, Icon, TextField and CodeEditor controls with a fixed-width accessible address field, a flexible CodeEditor surface, and a constrained calculated result. It has no Cancel, Apply or Restore buttons; Enter commits, Escape cancels, and leaving the editor commits. Completion acceptance and IME composition take priority over commit/navigation. Pending edits are preserved while using editor controls and applied atomically with formatting or worksheet changes. Formula entry supports Escape cancellation, Enter commit/navigation, partial references and genuine pointer reference picking. Native entry uses the same completion vocabulary, including in formulas with leading whitespace. Accepting a completion rechecks the word at the live caret before replacing any text. Menus and panels release vendor keyboard ownership; dialogs show inline validation and block grid input.

The engine root remains mounted through cell/style/geometry changes. Protected edits defer data/presentation replacement until commit/cancel. Fractional header resize previews only engine measure channels and commits one immutable workbook change on release. Only the initiating pointer controls a resize or formula-reference drag. A resize uses its final release coordinates. Escape, blur, pointer cancellation, loss of capture, permission loss and teardown restore original measures. A canceled formula-reference drag inserts nothing. Optional host blur subscriptions avoid requiring a global application event bus. Row/column header menus and header Delete/Backspace use canonical structural commands; changes intersecting merges require shared-modal confirmation. Worksheets support insert-before and wraparound left/right moves.

An address in Go To must be within the worksheet shown by the grid and fit the range operation limit. A rejected address retains the previous selection and shows field feedback. Delete and Backspace clear cells after navigating from a header selection back to a cell.

Native text entry shall fit inside the existing cell or complete merged span without changing row heights, column widths or neighboring cell positions. Its input stays out of table sizing, inherits the cell's font, padding and text color, and restores temporary positioning on commit/cancel. Frozen anchors retain sticky positioning. Text and formula-reference highlighting remain visible in both themes; the formula mirror follows single-line input alignment instead of moving merged-cell text to the top of its span.

Initial engine adoption must not steal keyboard focus from chrome controls already being used. Later worksheet switches restore grid focus. Reference presentation reserves the fixed viewport's space during lazy engine loading, so adopting the grid cannot move the worksheet controls between pointer press and release. Hosts retain ownership of viewport sizing through the public grid hook.

Save appears when the editor has a workbook session (SE-SESSION-1.4); its status reads Saving or Autosaving, then Saved or Autosaved. Saving never starts merely from viewing or selecting; edits made while a save is in flight remain dirty. Historical views force Reading and keep the host-controlled banner until the host restores the current version. The full preset keeps an additional dedicated Suggestions pane; hosts may replace built-in panels.

Implementation: `src/editor/use-editor.ts`, `src/editor/editor-formula-bar.tsx`, `src/engine/workbook-grid.tsx`, `src/engine/header-resize.ts`.

Verification: `src/editor/use-editor.test.ts`, `src/engine/native-formula.test.tsx`, `e2e/native-cell-editing.spec.ts`, `e2e/interaction-parity.spec.ts`, `e2e/grid-input.spec.ts`, `e2e/full-editor.spec.ts` and the pinned [comparison](HOST-COMPATIBILITY.md).

## SE-CHROME-5 - Grid zoom and visual integration

### SE-CHROME-5.1 - Grid zoom and visual integration

Zoom scales grid cell text, row heights, column widths and headers inside the fixed grid viewport. Editor width/height, toolbar, formula bar, worksheet tabs, sidebar and zoom controls do not scale. Default and authored grid borders and selection/reference/presence strokes remain one CSS pixel at every supported zoom level. Resizing headers converts pointer deltas back to canonical workbook dimensions; changing zoom never authors workbook geometry. Visible selection edges enclose all four sides in light and dark themes, including ranges clipped by frozen columns or scrolling.

During a pointer drag, the local perimeter shall follow the engine's current highlight before the same paint. Geometry work coalesces into one queued animation frame without postponing it for later pointer events or waiting for parent selection/statistics updates. Ordinary rectangular ranges measure their corners instead of scanning every selected cell; merged or hidden endpoints retain their complete bounds. Controlled selection echoes do not interrupt the live drag or scroll its anchor back into view. Outlines resume when React Strict Mode restarts the grid effects. All outlines in a frame share the parsed worksheet merges. Revealing a cell scrolls each axis by the smallest distance needed to show the cell or, for a cell larger than the viewport, to fill the visible body. Repeating a reveal keeps the viewport steady.

Selection, formula-reference and presence overlay containers shall be clipped to the visible cell body, excluding both sticky header bands and scrollbar gutters. Header bounds use the live row and column headers as well as the corner, including at fractional zoom and across frozen columns. The vendor fill handle shall also be clipped there, so an offscreen selection cannot paint or intercept clicks over headers; scrolling back restores its visible handle.

The embedded toolbar uses icon-only action triggers and the public ToolbarRow default appearance. All triggers have accessible names and tooltips. Full mode retains labelled application menus. Worksheet controls use public Tabs with a scrollable tab list with Add immediately after the final tab and a separate fixed zoom control, without an ellipsis menu, close marks or a zoom-reset control. Double-click, F2 and Rename open editing directly inside the worksheet tab. Enter/blur commits a valid unique normalized name, Escape cancels, and invalid Enter submissions remain editable with feedback (leaving an invalid field cancels). Rename and structural commands preserve pending formula edits and remap references.

Implementation: `src/engine/workbook-grid.tsx`, `src/engine/worksheet-presentation.ts`, `src/engine/header-resize.ts`, `src/editor/editor-formula-bar.tsx`, `src/editor/sheet-bar.tsx`, `src/editor/editor-toolbar.tsx`, `labs/src/reference.css`.

Verification: `src/engine/grid-geometry.test.ts`, `src/engine/grid-frames.test.tsx`, `src/engine/selection-publication.test.ts`, `e2e/selection-rendering.spec.ts`, and existing editor suites cover geometry, single-frame drag updates, native fill-handle clipping, scrolling, frozen columns, inline rename and formula ownership across the three lab presets.

## SE-CHROME-6 - Chrome surfaces and grid boundaries

### SE-CHROME-6.1 - Chrome surfaces and grid boundaries

Cell secondary clicks cancel the browser context menu before opening the shared application menu. Native text-editing fields retain their own text context menu. Header context actions and selection behavior remain available.

Unstyled cells use the library canvas token (white in light mode); row and column headers use the slightly shaded surface token. Authored fills and selected-cell/header states retain their meaning. Toolbar rows use the canvas background and popup menus keep the library's default menu surface. The full menubar spans the editor width without a border. Full-mode action buttons share one scrolling icon toolbar; font, size, color, number-format and unit fields remain readable controls. The embedded action trigger uses the public three-line glyph and a standard bordered button variant, inset from the toolbar edge. The formula row has no extra surrounding box; the address and formula fields retain their normal borders.

Sticky header backgrounds stay opaque, including selected headers: the selection token is tinted over the surface instead of exposing cells beneath it. Column headers own their bottom border, and row headers and the corner own their right border, so these one-pixel edges stay visible while cells scroll underneath. The adjacent resting cell omits its duplicate default seam; authored and clipboard borders retain their own paint. Header content pixels remain unchanged during vertical/horizontal scrolling in both themes and at fractional zoom.

Add Worksheet sits immediately after the last worksheet inside the scrolling tab list, including when tabs overflow. Zoom remains separate at the trailing end or on a second mobile row. The grid reserves its own vertical scrollbar gutter and confines overlays to its viewport; a collapsed or expanded dock panel cannot cover the scrollbar.

Implementation: `src/editor/spreadsheet-editor.tsx`, `src/editor/sheet-bar.tsx`, `src/engine/workbook-grid.tsx`, `labs/src/reference.css`.

Verification: `e2e/sticky-headers.spec.ts`, `e2e/chrome-layout.spec.ts`, `src/editor/editor-toolbar.test.tsx`, existing editor and lab browser suites.

## SE-CHROME-7 - Text size and color controls

### SE-CHROME-7.1 - Text size and color controls

The full toolbar shall use the public NumberField for font size, with IncreaseFontSizeGlyph and DecreaseFontSizeGlyph step buttons. Buttons and plain arrow keys move to the nearest larger or smaller preset; an arbitrary size, including a fractional size, remains valid between presets. Sizes are CSS pixels, with a visible px suffix, bounded from 1 to 400. Embedded mode opens the same field from its named font-size icon, preserving the icon-only toolbar. Field edits apply on Enter, blur or a step, without restore/apply/cancel controls.

Both full and embedded toolbars shall expose public ColorSwatchButton controls for Text color and Cell fill. FontColorGlyph and BackgroundColorGlyph sit above a bar showing the authored color, or an empty bar when unset. Each button opens a public Popover with ColorSwatchPicker presets, a ColorField for custom entry and its full picker, and a Clear command that removes only that color property. Picking a preset or clearing closes the palette and restores focus to its trigger. The controls retain provider glyph overrides and the library's default appearance. The reference stylesheet owns only editor layout and sizing.

These controls use the existing formatting transaction path: they format the selected range, compose pending formula input atomically, support undo/redo and stage review suggestions. Disabled editing prevents changes and closes open formatting popovers. No calculation or serialized workbook contract changes.

Implementation: `src/editor/text-format-controls.tsx`, `src/editor/editor-toolbar.tsx`, `src/editor/editor-commands.ts`.

Verification: `src/editor/editor-toolbar.test.tsx`, `e2e/text-format-controls.spec.ts`, `e2e/labs.spec.ts`, `e2e/chrome-layout.spec.ts`.

## SE-CHROME-8 - Shared React context menu

### SE-CHROME-8.1 - Shared React context menu

Secondary click, Shift+F10 and the Context Menu key shall open the shared React context menu for the selected cells. Clicking outside the selection first selects the clicked cell; clicking within a range keeps that range. The menu offers clipboard, clear, row/column structure, formatting, comments and suggestion navigation, with disabled states matching the current mode and host permissions. Escape dismisses and restores focus. The vendor context menu shall stay disabled. Worksheet tabs shall expose a shared context menu for sheet actions. Context commands show public library glyphs and only supported shortcut hints. The pinned library supplies dedicated font, numeric-format, decimal, alignment, border, wrap, merge/unmerge, cut, add-row, comment and file glyphs, documented in `docs/UI-COMPONENTS-ICON-REQUEST.md`. Secondary-clicking an inactive worksheet does not activate it.

Implementation: `src/editor/editor-menus.ts`, `src/editor/spreadsheet-editor.tsx`, `src/engine/workbook-grid.tsx`.

Verification: `e2e/full-editor.spec.ts` (SE-CHROME-8.1, SE-CHROME-2.1, SE-REVIEW-5.1).
