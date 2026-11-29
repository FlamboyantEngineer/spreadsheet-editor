# Calculation contract

## SE-CALC-1 - Exact values

### SE-CALC-1.1 - Exact values

Numeric literals, including exponent notation, parse from strings into reduced rational values. Exact results serialize as `{ kind: 'number', numerator: string, denominator: string, approximate: false }`, with a positive denominator. Arithmetic and comparisons never convert these values through binary floating point. `1E-25`, `1-1E-25`, `1-(1-1E-25)`, `1/3*3` and cancellation at `1E-250` remain exact. JavaScript numeric input is accepted for compatibility but cannot restore digits already lost by its caller.

Display rounds the exact ratio once, with half-even ties, to configurable significant digits (32 by default), with decimal, automatic or fraction notation. Explicit rounding functions change the value using their documented direction; ROUND uses halves away from zero. No display option changes subsequent calculations.

Non-rational operations use a per-calculation decimal context (default 80 significant digits, supported range 16–1000). They serialize an approximate rational decimal with `approximate: true` and `precision`. Dependent arithmetic retains the approximation marker. The display prefixes these results with `≈` unless disabled. Perfect rational square roots and integer powers remain exact, including for host values with unreduced fractions. Digit limits count the magnitude of each numerator and denominator regardless of sign. Logarithms and inverse functions evaluate the exact distance from a domain boundary before rounding when the argument is close to ±1.

Implementation: `src/calculation/rational.ts`, `src/calculation/values.ts`, `src/calculation/format.ts`.

Verification: `src/calculation/evaluator.test.ts`, `e2e/editor.spec.ts` (SE-UI-1.1, SE-CALC-1.1).

A numeric scalar passed to VALUE retains its rational value, approximation metadata and provenance. A numeric argument with a physical unit or kind yields `#VALUE!`. Integer-only parameters accept equivalent unreduced whole fractions. Both signs of zero have the same logical value.

## SE-CALC-2 - Workbook evaluation

### SE-CALC-2.1 - Workbook evaluation

Formulas parse into a syntax tree; no authored formula reaches JavaScript evaluation or code generation. Cross-sheet references are case-insensitive, unquoted names may use letters and digits of any script, quoted names and absolute addresses are supported, and whole-row/column ranges are bounded by calculation extents (authored data, canonical inputs, identities, explicit geometry, merges and unit formats). Visual styles, comments, contributor markers and display-only formats can extend the viewport without changing calculation ranges. A bounded reference tokenizer also serves draft highlighting and reference rewrites, preserving worksheet qualifiers, range spacing, absolute axes and host bindings. A percent sign before an operand, including a host binding, error literal or Unicode worksheet reference, computes a remainder. A trailing percent sign computes a percentage. Error tokens become typed errors and quoted strings retain their literal text. Cells are memoized within one calculation. Cycles, invalid references, numerical errors, unknown functions and work-limit failures produce typed error values. IF and IFERROR evaluate only the selected branch. Text compares case-insensitively with one fixed collation (`en-US`), never the runtime's locale, so client and server calculation agree. Hosts may resolve names and synchronous custom functions explicitly.

ISNUMBER, ISTEXT, ISBLANK and ISLOGICAL return false for an error value. ISNONTEXT returns true. These predicates inspect errors from a referenced cell or an inline expression.

Every formula on an evaluated circular dependency returns `#CYCLE!`, regardless of evaluation order or error handlers inside the cycle. Formulas outside the cycle can handle that calculated error normally. Untaken branches do not introduce cycles.

The exported `SUPPORTED_FUNCTIONS` array is sorted by name and derived from executable functions and aliases. The initial families below are retained; the executable catalog now also covers all 154 supported worksheet names and aliases from the pinned registry in [FUNCTION-CATALOG.json](FUNCTION-CATALOG.json). Additions include conditional aggregates, lookups, calendar/text functions, hyperbolic math and stable EXPM1/LOG1P. Pending registry entries remain unsupported. Families:

- Logic: IF, IFERROR, AND, OR, NOT, TRUE, FALSE, ISERROR, NA.
- Aggregates: SUM, PRODUCT, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTBLANK, SUMSQ.
- Arithmetic: ABS, SIGN, SQRT, POWER, MOD, ROUND, ROUNDUP, ROUNDDOWN, INT, TRUNC, CEILING, FLOOR, QUOTIENT.
- Approximate math: PI, SIN, COS, TAN, ASIN, ACOS, ATAN, EXP, LN, LOG, LOG10.
- Statistics: VAR.S, VAR.P, STDEV.S, STDEV.P.
- References: ROW, COLUMN, ROWS, COLUMNS.
- Text and type checks: LEN, LEFT, RIGHT, MID, LOWER, UPPER, TRIM, CONCAT, CONCATENATE, VALUE, ISNUMBER, ISTEXT, ISBLANK.

Default bounds are 250,000 populated cells, 200 worksheets, 10,000 characters per input cell, 10,000 digits per numerator/denominator, 2,000,000 evaluation operations and expression depth 128. The parser bounds nested syntax at 256 levels. Dependency chains use an explicit resumable stack; each formula is separately limited to 10,000 cumulative addressed cells before range allocation. Numeric size and evaluation limits bound resource usage rather than introducing rounding. The synchronous API permits explicit limits within the arithmetic engine's maximums. Over-budget cell computations return `#LIMIT!`, including a canonical input, host name or host function whose numeric magnitude exceeds the calculation’s digit budget. A malformed or oversized workbook is rejected before evaluation.

Implementation: `src/model/formula-parser.ts`, `src/model/formula-reference-token.ts`, `src/calculation/evaluator.ts`, `src/model/workbook.ts`.

Verification: `src/calculation/evaluator.test.ts`, `src/model/formula-references.test.ts`, `src/model/workbook.test.ts`.

## SE-CALC-3 - Server transport and parity

### SE-CALC-3.1 - Server transport and parity

`CalculationProvider.calculate(workbook, options, signal)` returns a versioned result. The HTTP provider posts a versioned request with a per-provider request id, and validates the response id, workbook dimensions, error tokens and rational fields. Exact numerator/denominator strings, temperature tags, provenance, captured host JSON and dependency keys survive transport unchanged. Response validation checks every numeric value, captured operand and dependency tuple. A result claiming formula-only dependency scope must include every authored formula and exclude value cells. An already-aborted HTTP request does not start transport. An unknown time zone is an invalid request (400). Cell keys use canonical JSON array serialization. Host JSON contains finite primitives, arrays or plain objects, with a depth limit of 32 and transport byte limits.

`handleCalculationRequest` accepts Fetch-standard Requests and returns Responses. It accepts POST requests with the `application/json` media type, including media type parameters, bounds streaming request bodies, validates inputs and caps requested limits at server ceilings. The HTTP provider settles when its caller aborts, even before headers arrive from a host-supplied transport. It cancels any late response, active body read, or unread HTTP error body. Transport errors retain their original status or cancellation reason. The transport has independent byte limits. The default request limit is 64 bytes per cell of the server's `maxCells` and the default response limit is 256 bytes per cell of the client's requested `maxCells`. Each default leaves at least 1 KiB for framing small workbooks. Hosts may set explicit limits for larger serialized values and metadata. A refused request gets `413` with `limit` set to `requestBytes` (the body was too large) or `workbook` (a workbook or calculation limit), and a `detail` message. Both sides validate cells against one list of error codes. Authentication and routing are supplied by the host. No server state or global arithmetic context is shared between requests.

Implementation: `src/calculation/provider.ts`, `src/calculation/http.ts`.

Verification: `src/calculation/operand-fidelity.test.ts`, `src/calculation/http.test.ts`, `e2e/editor.spec.ts` (SE-UI-2.1).

Native and HTTP calculations share the capture limits of 256 characters per resolved operand name, 200,000 per formula and 100,000 distinct captures per workbook. A capture exceeding a limit produces a local `#LIMIT!` error and other cells remain available.

## SE-CALC-4 - Quantities and calendar values

### SE-CALC-4.1 - Quantities and calendar values

Numeric values may carry the unchanged seven-axis SI dimension vector, physical `quantityKind`, `temperature: 'absolute' | 'difference'`, and opaque namespace/revision `provenance`. Angle and information remain distinct even with zero SI vectors; their derived powers remain explicit kind metadata. Scalar operations preserve physical kind. Incompatible explicit kinds (including torque/energy) or conflicting revisions in one provenance namespace return `#VALUE!`. Provenance unions across arithmetic, aggregates, rounding and host-derived dependencies. Extremes, medians and ranks retain the source revisions of every numeric candidate they compare, including candidates other than the selected value. Conflicting revisions produce `#VALUE!` and more than 128 namespaces produce `#LIMIT!`, including when ATAN2 combines coordinate provenance.

The complete pinned unit catalog and decimal/binary prefixes are portable source data in `unit-catalog.ts`. Factors, divisors and affine offsets are strings. Pi-based angle factors use the isolated approximation context. Aliases are case sensitive: literal `C`/`F` mean coulomb/farad; Excel CONVERT has separate temperature-code aliases. Unit-configured cells can interpret C/F as temperatures only when their expected dimension explicitly says Temperature. Expected dimensions accept case-insensitive category names or unit expressions. Equivalent compound units retain the same angle and information powers independent of factor order, including derived units such as lumens and lux. Older canonical inputs with differently ordered angle and information factors keep their original metadata and remain compatible. CONVERT uses the calculation’s precision, integer budget and word size in both directions. Word units require the positive bounded integer-string `options.wordSizeBits` (1–100000); no architecture size is assumed.

Standalone pure-temperature literals, including kelvin and authored signed affine literals, are absolute. Absolute minus absolute yields a difference; absolute plus difference and difference plus absolute yield absolute; differences add/subtract as differences. Absolute plus absolute and difference minus absolute are invalid. Calculated absolute temperatures cannot be negated; authored signed temperature literals apply their sign before conversion. AVERAGE/comparison reject mixed absolutes and differences. Averaging absolute values preserves their kind, without illegally summing absolutes. Compound temperatures use scale without affine offset. Difference display converts using scale only. Old version-1 untagged pure temperatures mean absolute at ingress; new outputs carry explicit tags.

Nonformula `Worksheet.inputValues` supply validated authored canonical values before primitive parsing. They bypass `inputUnit` inheritance, preserving stored SI values while the formula bar retains the original edit text. Applying a display format never mutates a canonical input. An authored apostrophe escape preserves literal text under unit formatting. A quantity literal can be followed by an arithmetic operator and a cell reference or function call.

Scalar function arguments (text counts, choice indices, rounding places, calendar fields and serials, and CONVERT magnitudes) reject SI quantities and zero-axis angle/information kinds instead of discarding their units. ATAN2 accepts compatible coordinate dimensions/kinds and retains their unioned provenance; incompatible coordinates return `#VALUE!`. Unit formatting validates normalized dimensions and non-SI kinds, so authored/canonical radian and information values retain their meaning.

Selection statistics reuse the same exact quantity kernel. Count includes nonempty values; sum and average are independently unavailable when their physical-kind, revision or temperature rules prohibit the operation. Absolute temperatures can have a valid average even when their sum is undefined. Mixed dimensions never produce a unitless statistic. Averages keep a compatible explicit physical kind in any input order, reject conflicting explicit kinds, and support the full selection size without an argument-count limit.

Calendar values remain rational serials. DATE resolves month and day overflow in Excel serial space, including fictitious 1900-02-29; EDATE/EOMONTH preserve day 60 and valid boundaries from serial zero through December 9999. Internal calendar fields never reapply DATE's short-year convention, and out-of-domain month shifts return `#NUM!`. Date presentation formats calendar fields in UTC without viewer-zone shifts. TODAY/NOW capture one clock per pass in `options.timeZone` (headless UTC). WEEKDAY supports modes 1–3 and 11–17.

Implementation: `src/calculation/values.ts`, `src/calculation/units.ts`, `src/calculation/unit-catalog.ts`, `src/calculation/calendar.ts`, `src/calculation/evaluator.ts`, `src/calculation/http.ts`.

Verification: `src/calculation/operand-fidelity.test.ts`, `src/calculation/quantity-metadata.test.ts`, `src/calculation/units.test.ts`, `src/calculation/dimensional-arguments.test.ts`, `src/calculation/calendar-boundaries.test.ts`, `src/calculation/summary.test.ts`, `src/calculation/core-numeric-corpus.test.ts`, HTTP/provider tests and Excel stored-context tests.

An accepted prefixed unit keeps its physical kind. A standalone unit raised to its first power retains both its physical kind and conversion offset. Compound products and quotients apply the scale of an affine unit. NOW and TODAY share one captured set of zoned calendar fields per calculation and apply the actual year at the serial calendar boundary.

An explicit seven-axis vector of zeroes without a physical kind behaves like a scalar in function arguments and unit-formatted formulas. TIME combines its supported integer hour, minute and second arguments exactly before reducing to a day fraction.

## SE-CALC-5 - Portable function semantics and dependencies

### SE-CALC-5.1 - Portable function semantics and dependencies

[NUMERIC-CORPUS.json](NUMERIC-CORPUS.json) records portable formula/quantity cases and their source revision. It supplements catalog membership with semantic aggregate, lookup, text, calendar, quantity and INDEX-shape fixtures. [NUMERIC-INTENTIONAL-DIFFERENCES.json](NUMERIC-INTENTIONAL-DIFFERENCES.json) records individual rational/default-precision/display/limit differences; it grants no family-wide exceptions.

ROWS and COLUMNS inspect the physical coordinates of a direct cell or range without reading its values. A single address counts as one, including a merged member, error cell or the calling cell. Reversed ranges have the same shape. Merges leave their individual grid coordinates intact. Whole-line references still depend on the worksheet’s calculation extent. The addressed-cell budget applies to value reads, so it does not limit direct shape queries. Invalid addresses and missing worksheets still return `#REF!`. Other arguments, including INDEX, TRANSPOSE and host calls, evaluate normally.

TEXT accepts a bounded explicit set of numeric masks (`0`, `#,##0`, optional 1–100 zero decimals, currency prefix or percent suffix) and calendar masks documented in `text-format.ts`. Unsupported masks, including names inherited from JavaScript objects, and quantities return `#VALUE!`. Windows-1252 CHAR/CODE remain separate from Unicode UNICHAR/UNICODE. INDEX truncates fractional indices, selects either vector axis, and preserves whole row/column/matrix results for zero axes and nested functions. Exact text lookup and wildcard criteria match text cells. Lookup return cells that are blank produce zero, while invalid coordinates keep their typed reference error. Exact integer LOG results are verified with rational powers before returning, so INT(LOG(8,2)) remains 3.

Two-argument LOOKUP searches the first column of a tall or square array and returns the aligned last-column value. In a wide array the first and last rows serve those roles. It skips blank and error-valued lookup keys, searches text keys for a text lookup value, and retains errors from the selected output. MATCH accepts a single row or column. VLOOKUP and HLOOKUP truncate fractional output indices and report a value error below one or a reference error beyond the table.

SUMPRODUCT and the multi-criteria IFS aggregates require matching row and column counts for their ranges. Ordered numeric criteria such as `">0"` compare only numeric cells and apply the calculation's digit limits. The legacy FLOOR and CEILING functions reject negative significance for a positive number with `#NUM!`. AND, OR and XOR ignore text and blank cells in references, report a value error if all are ignored, and propagate an error from any input even after an earlier logical value determines the answer.

`CalculationResult.dependencies` records actually-read canonical JSON `[sheetId,x,y]` cell tuples and used-extent worksheet IDs. Invalid grid coordinates produce typed errors with no out-of-grid dependency keys. On a complete pass the native calculator records an entry for every formula cell and none for value cells, and marks this with `scope: 'formulas'`. If the pass exhausts its operation budget, it omits that mark. A draft treats cells with unrecorded dependencies as pending when the scope is unknown. A formula that reads a value cell does not suspend; reading a formula cell that is not calculated yet suspends the reader without capturing a stack, so evaluation cost does not depend on whether a range sits above or below its data. Each worksheet's calculation extent is read once per calculation. Lazy untaken branches add no dependencies. Collection shares addressed-cell budgets and resumable evaluation. A resumed range charges only its unread cells against the remaining operation budget. The evaluator supports 1,200-cell chains within the existing limits. FormulaHost name/call callbacks receive the originating formula and cell context. Optional bounded `hostContext` is captured separately from native values in result context and span-keyed operands, for immutable later export.

Implementation: `src/calculation/evaluator.ts`, `src/calculation/extended-functions.ts`, `src/calculation/text-format.ts`, `src/calculation/rational.ts`.

Verification: `src/calculation/operand-fidelity.test.ts`, `src/calculation/core-numeric-corpus.test.ts`, `src/calculation/quantity-metadata.test.ts`, `src/calculation/parity.test.ts`, `src/calculation/catalog.test.ts`, `src/calculation/evaluator.test.ts` and `src/calculation/publication.test.ts` (SE-4).

ROW and COLUMN use the top-left coordinate of a rectangular or whole-line reference, including reversed ranges. TRIM removes and collapses ordinary ASCII spaces while preserving nonbreaking spaces, tabs and line breaks. In conditional aggregates, a literal error code matches that error in the criteria range. Other equality and wildcard predicates can pass over error cells. Ordered text criteria compare text cells. Errors in the criterion itself propagate.

MEDIAN counts booleans and numeric text supplied directly, ignores them in references and propagates invalid direct text. Lookup keys compare within their number, text or boolean type and skip empty search cells. SWITCH propagates a target error before evaluating case expressions. UNICODE returns `#VALUE!` for text containing an unpaired surrogate.

## SE-CALC-6 - Exact locale and currency formatting

### SE-CALC-6.1 - Exact locale and currency formatting

Optional `CellFormat.locale` and `.currency` default to en-US/USD. Unsupported locales or currency codes fail workbook ingress with useful errors. Existing default decimal counts remain unchanged. Currency uses Intl currency codes and locale placement/grouping; percentages and serial calendars use the same requested locale. Fixed/scientific numeric formatting never converts authored values through binary Number arithmetic. Exact decimal-string Intl formatting is used on supporting runtimes, with a tested BigInt/string/format-parts fallback that uses the currency’s resolved fraction digits, including zero-digit and three-digit currencies. The fictitious leap date is localized using calendar fields, not converted through a viewer time zone.

Implementation: `src/calculation/cell-format.ts`, `src/calculation/calendar.ts`, `src/model/workbook.ts`.

Verification: `src/calculation/cell-format.test.ts`, `src/calculation/quantity-metadata.test.ts` (EUR/de-DE, USD/en-US, integers beyond 2^53, negative currency, percent, leap day, forced fallback).
