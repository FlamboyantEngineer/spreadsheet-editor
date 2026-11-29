# Optional Excel boundary

## SE-XLSX-1 - Import and loss reporting

### SE-XLSX-1.1 - Import and loss reporting

The Node-only `/excel` entry needs the optional peer dependencies `exceljs`, `fflate`, `parse5` and `saxes`. It exposes `importXlsx(bytes, { signal, timeoutMs })`. Conversion runs in a child with a 640 MiB heap, 768 MiB RSS watchdog, two-minute ceiling and 100 MiB output ceiling. ZIP metadata is checked before decompression. Limits include 20 MiB input, 128 MiB expansion, 8,192 entries and 32 MiB per part. The XML parser enforces depth, and the importer requires canonical paths, ordinary workbook main type, and unencrypted workbooks without macros, DOCTYPE or custom entities. Packages are limited to 200 worksheet parts and 250,000 explicitly stored cells, including styled blanks, before ExcelJS parsing.

Conversion retains worksheet order and names, raw numeric XML strings, authored and expanded shared formulas, merges, widths, heights and frozen columns. Excel numeric cells must have an exact source lexeme. Empty cells can retain formatting without allocating authored values, and empty rows can retain their heights. Excel text uses the workbook's literal text notation when its spelling could be interpreted as a formula, number or quantity. Excel formula caches are discarded. Conversion never calculates. Common fonts, solid fills, per-side borders, wrapping, alignment, theme and indexed colors, and number, date, time and unit presets become authored formatting. Imported styles use the editor's one style spelling (`key: value` pairs joined by `; `, SE-CHROME-1.1), so an imported cell and the same formatting applied in the editor store identical text. Unsupported features produce grouped warnings with a disposition, count and at most five example locations. Hidden content becomes visible and frozen rows and print state are skipped. Rich text, hyperlinks and static Excel errors become plain text. Comments, conditional formatting, charts, tables and similar unsupported features are reported. Imported authored cells receive system provenance. Explicit empty strings retain their text type. Removing an internal or external hyperlink preserves the cell’s own value or formula and reports its address. Workbook-defined names that cannot be transferred are reported by name.

Cell formatting retains simultaneous underline and strikethrough, whole-level indentation and thin, medium, thick, double, dotted, dashed and medium-dashed side borders through a round trip. Other Excel side strokes use a thin solid fallback with an import warning.

The host prepares calculations, presents the loss report and owns preview/commit. `onImportXlsx` returns the explicitly confirmed workbook or null. The labs demonstrate a read-only server-prepared preview with no client reevaluation; cancellation preserves the current workbook. If the workbook or an active cell draft changes while the import is pending, the editor keeps that edit and asks the user to retry.

Implementation: `src/excel/process.ts`, `src/excel/worker.ts`, `src/excel/guard.ts`, `src/excel/xlsx-xml.ts`, `src/excel/worksheet-xml.ts`, `src/excel/convert.ts`, `src/excel/import-cell.ts`, `src/excel/styles.ts`, `src/excel/colors.ts`, `src/excel/borders.ts`.

Verification: `src/excel/excel.test.ts`, `src/excel/round-trip.test.ts`, `src/editor/use-editor.test.ts`, `e2e/interaction-parity.spec.ts` through import preview and cancellation.

## SE-XLSX-2 - Captured-result export

### SE-XLSX-2.1 - Captured-result export

`exportXlsx(workbook, result, { signal, timeoutMs })` uses a separate bounded child and allows at most two concurrent exports per Node process (a third rejects with status 503). It never calculates or reads live external services. It verifies matching worksheet and result shapes, writes ordinary formulas with existing caches, inlines recorded named and external operands by parser span, and emits stored values for units and EXPM1/LOG1P. Unsupported formulas retain expressions without caches. Malformed formulas retain authored text. When a supported formula's cache exceeds the cell text limit or contains characters the exporter cannot represent, the formula is retained without a cache and the loss is reported. Unrepresentable ordinary cell text rejects export with the worksheet and cell address. Excel recalculation-on-open and recalculation-on-save are disabled. Styles, geometry, merges and frozen columns are retained. Comments, suggestions and contributor metadata are omitted.

The host supplies authorized immutable stored results, route/access policy, attachment headers, source provenance and download orchestration. The browser callback is an integration seam, not a trusted storage or authorization boundary. See [HOST-COMPATIBILITY.md](HOST-COMPATIBILITY.md).

Implementation: `src/excel/process.ts`, `src/excel/write.ts`, `src/excel/write-formula.ts`, `src/excel/protocol.ts`.

Verification: `src/excel/excel.test.ts`, `src/excel/write-formula.test.ts`, the package check through both packaged child-process paths, and `e2e/interaction-parity.spec.ts` through preview/cancel/replace/download.

The labs worker resolves ExcelJS as an installed Node dependency instead of bundling its optional transport integrations. Local XLSX conversion requires no cloud SDK or application service.

## SE-XLSX-3 - Host formula capabilities and bounded captured text

### SE-XLSX-3.1 - Host formula capabilities and bounded captured text

Import/export accept `options.formulaCapabilities: ExcelFormulaCapabilities`, containing a serializable `hostFunctions` list of `{ name, aliases?, capturedText? }`. The default list is empty; `capturedText` defaults to `plain`. Hosts explicitly declare their external function catalog, including any application-specific names. Declarations cannot override built-ins. Names and aliases normalize to uppercase, are unique ASCII formula identifiers of at most 128 characters, and are bounded to 128 functions and 16 aliases per function. Unknown properties, callbacks and unsupported policies reject before spawning and again inside the child.

Captured external calls use their exact parser span and matching authored formula, including repeated calls and dynamic/nested arguments. Declared aliases follow the same captured-operand path. Names retain their existing captured behavior. Conversion never resolves a missing operand or invokes a host function. Undeclared/unsupported functions remain formulas without caches and receive an explicit warning; unavailable/unrepresentable captured operands use stored-result fallback with a warning.

For a direct declared `html-to-text` host call, its frozen cached result receives the same plain-text projection as its inlined operand. When the plain result exceeds the 255-character formula-literal bound, the exporter retains it as ordinary stored cell text up to 32,767 characters and reports the formula loss. If neither an Excel formula nor a stored result is representable, the exporter reports that loss and retains the authored formula as cell text. Derived formula results remain the supplied captured results. Export does not evaluate an expanded formula.

`html-to-text` uses parse5's HTML parser and entity decoder. Script, style, embedded, interactive and other nontext subtrees are omitted, BR becomes newline, and formula quotes are escaped after extraction. Parsing is bounded to 65,536 input characters, 8,192 tree nodes and depth 128. Formula string literals are limited to 255 characters, complete formulas to 8,192, and cell strings to 32,767. XML control characters and unpaired surrogates reject literal representation. A representability failure produces an explicit loss outcome.

The child receives capability data inside the bounded request. Import requests and export responses use a length-prefixed JSON header followed by the binary XLSX bytes. The export header carries the conversion report through the same process for both export APIs. Export requests remain bounded JSON. Process cancellation, heap, RSS, time and output limits apply, with at most two concurrent exports.

Implementation: `src/excel/capabilities.ts`, `src/excel/captured-text.ts`, `src/excel/inline-operands.ts`, `src/excel/write-formula.ts`.

Verification: `src/excel/excel.test.ts` (generic FOO, aliases, repeated/dynamic/nested calls, explicitly supplied example descriptors, default absence, HTML/entities/BR/unsafe markup, projected caches and long stored-text fallback, missing context, limits and request validation), `src/excel/write-formula.test.ts` (unrepresentable rich projection and stored-result loss).

## SE-XLSX-4 - Exact projection, format metadata and conversion reports

### SE-XLSX-4.1 - Exact projection, format metadata and conversion reports

`exportXlsx` preserves its byte-returning API. Additive `exportXlsxWithReport` returns `{ bytes, report }` with grouped warnings, bounded examples, and explicit `stored-value`/`not-exported` dispositions. It never computes or performs live lookups.

Currency formats use ISO currency codes and Excel locale-ID tags. Recognized locale and currency metadata round trips through import. The supported Excel locale IDs include en-US, de-DE, en-GB, fr-FR, es-ES, it-IT, ja-JP, ko-KR, zh-CN, zh-TW, pt-BR, nl-NL, sv-SE, da-DK, fi-FI and nb-NO. Other valid locales export with the default Excel locale and an explicit loss warning. Import reads date and time fields independently of quoted text and bracketed modifiers. Unsupported modifiers and elapsed time generate warnings. Date and date-time values in 1904-system workbooks are normalized to the editor's calendar, and time-only values keep their serials. In the 1900 calendar, serials including day 60 remain unchanged. An explicitly ISO-typed date cell (`t="d"`) imports as literal text in General format. Its original spelling, including fractional seconds and time zone offsets, survives export and reimport in either workbook calendar. The report groups these cells under `iso-date-text` with a `stored-value` disposition. Formula cells with date caches retain the formula and discard the cache. Raw decimal XML and text-backed large integers preserve exact digits. Export includes explicitly formatted blank cells beyond the authored value rows.

Canonical numeric overrides export their accepted stored values. Units and temperature meaning export as displayed stored text. The report identifies lost canonical, temperature, kind, input-unit, expected-dimension and provenance metadata. Native Excel numbers must round-trip exactly at 15 significant digits and fall within the supported nonzero magnitude range, with the larger upper limit available for formula caches. Exact numbers that exceed those limits become decimal or fraction text, with a conversion warning. This also applies to cached formula results while preserving the authored formula. [Excel calculation limits](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits) · [Excel native number ranges](https://learn.microsoft.com/en-us/office/client-developer/excel/excel-worksheet-and-expression-evaluation#numbers)

Implementation: `src/excel/convert.ts`, `src/excel/export-values.ts`, `src/excel/write.ts`, `src/excel/contracts.ts`.

Verification: `src/excel/excel.test.ts` (EUR/de-DE and USD/en-US, percentages, negative values, large integers, leap-day serials and unsupported-locale warnings), `src/excel/round-trip.test.ts` (modifiers, 1904 calendar and blank formatting), `src/excel/write-formula.test.ts` (exact native or text conversion for stored numbers and caches).
