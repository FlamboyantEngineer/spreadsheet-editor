import ExcelJS from 'exceljs';
import { formatWorksheetCell } from '../calculation/cell-format.js';
import type { CalculationResult } from '../calculation/evaluator.js';
import { formatCellValue } from '../calculation/format.js';
import { assertCalculationResult } from '../calculation/http.js';
import { type CellValue, isNumeric } from '../calculation/values.js';
import { isString } from '../model/decoding.js';
import { parseCellStyle } from '../model/editing.js';
import { requireDefined } from '../model/require-defined.js';
import type { CellFormat } from '../model/review.js';
import {
  formatSpreadsheetAddress,
  parseSpreadsheetAddress,
} from '../model/spreadsheet-addressing.js';
import {
  assertWorkbook,
  type CellInput,
  type Workbook,
  worksheetNameKey,
} from '../model/workbook.js';
import { hostFunctionMap, validateFormulaCapabilities } from './capabilities.js';
import { excelTextProblem } from './captured-text.js';
import type {
  ExcelFormulaCapabilities,
  ExcelHostFunction,
  XlsxExport,
  XlsxReport,
} from './contracts.js';
import { excelValue, numericTextWarning } from './export-values.js';
import { encodeSharedText } from './string-value.js';
import { exportCellStyle, exportNumberFormat, numberFormatLoss } from './styles.js';
import { createWarnings, type ReportedWarning } from './warnings.js';
import {
  type FormulaTextRepairs,
  recordFormulaText,
  writeManualWorkbook,
} from './write-archive.js';
import { exportFormula } from './write-formula.js';

type Sheet = Workbook['worksheets'][number];
type Warn = (warning: ReportedWarning) => void;

/** What every worksheet of one export shares. */
interface ExportContext {
  warn: Warn;
  report: XlsxReport;
  formulaText: FormulaTextRepairs;
  style: ReturnType<typeof createStyleWriter>;
  result: CalculationResult;
  sheetNames: ReadonlyMap<string, string>;
  functions: ReadonlyMap<string, ExcelHostFunction>;
}

/** One authored cell being exported, with its stored value and number format. */
interface ExportCell {
  sheet: Sheet;
  cell: ExcelJS.Cell;
  x: number;
  y: number;
  value: CellValue;
  format: CellFormat | undefined;
  location: string;
}

/** Metadata XLSX cannot keep for a cell, reported before the cell is written. */
function metadataLosses(context: ExportContext, target: ExportCell) {
  const { format, value, location, sheet } = target;
  const formattingLoss = numberFormatLoss(format);
  if (formattingLoss)
    context.warn({
      code: 'number-format',
      message: formattingLoss,
      location,
      disposition: 'not-exported',
    });
  const address = formatSpreadsheetAddress(target.x, target.y);
  const canonical = sheet.inputValues?.[address];
  if (canonical)
    context.warn({
      code: 'canonical-input',
      message:
        'Canonical numeric metadata is projected as the stored value; XLSX does not retain the canonical override or its provenance.',
      location,
      disposition: 'not-exported',
    });
  if (isNumeric(value) && ('temperature' in value || value.quantityKind || 'provenance' in value))
    context.warn({
      code: 'quantity-metadata',
      message:
        'Quantity and provenance metadata are retained in displayed stored text where applicable, but XLSX does not retain the typed metadata.',
      location,
      disposition: 'not-exported',
    });
}

/** Quantities become stored text, formulas keep their frozen results, other values export as-is. */
function writeContent(context: ExportContext, target: ExportCell, input: CellInput | undefined) {
  const { cell, value, format, location } = target;
  const raw = isString(input) ? input : null;
  const formula = raw?.trimStart().startsWith('=') ? raw : null;
  if (formula) context.report.formulas++;
  if (isNumeric(value) && (format?.kind === 'unit' || value.dimension || value.quantityKind)) {
    cell.value =
      format?.kind === 'unit'
        ? formatWorksheetCell(value, format, { significantDigits: 10000 })
        : formatCellValue(value, { significantDigits: 10000 });
    context.warn({
      code: 'quantity-text',
      message:
        'A quantity is exported as stored text to preserve its units and temperature meaning.',
      location,
    });
  } else if (formula) {
    const exported = exportFormula(
      formula,
      { sheetId: target.sheet.id, x: target.x, y: target.y, value },
      {
        result: context.result,
        functions: context.functions,
        sheetNames: context.sheetNames,
        warn: (warning) => context.warn({ ...warning, location }),
      },
    );
    recordFormulaText(context.formulaText, cell, exported);
    cell.value = exported;
  } else {
    const stored = excelValue(value);
    cell.value = stored;
    const numericText = numericTextWarning(value, stored);
    if (numericText) context.warn({ ...numericText, location });
  }
}

/* ExcelJS caches serialized styles by object identity. Adjacent cells often have identical styling. */
function createStyleWriter() {
  let previous: { css: string | undefined; style: Partial<ExcelJS.Style> } | undefined;
  return (css: string | undefined, format: CellFormat | undefined) => {
    const numFmt = exportNumberFormat(format);
    if (previous && previous.css === css && previous.style.numFmt === numFmt) return previous.style;
    const style = { ...exportCellStyle(parseCellStyle(css)), numFmt };
    previous = { css, style };
    return style;
  };
}

function writeCell(
  context: ExportContext,
  { sheet, output, values }: { sheet: Sheet; output: ExcelJS.Worksheet; values: CellValue[][] },
  { input, x, y }: { input: CellInput | undefined; x: number; y: number },
) {
  const address = formatSpreadsheetAddress(x, y),
    location = `${sheet.name}!${address}`;
  const target: ExportCell = {
    sheet,
    cell: output.getCell(y + 1, x + 1),
    x,
    y,
    value: values[y]?.[x] ?? null,
    format: sheet.formats?.[address],
    location,
  };
  context.report.cells++;
  metadataLosses(context, target);
  writeContent(context, target, input);
  const { cell } = target;
  if (isString(cell.value)) {
    const problem = excelTextProblem(cell.value);
    if (problem) throw new RangeError(`${location}: ${problem}`);
    cell.value = encodeSharedText(cell.value);
  }
  cell.style = context.style(sheet.style?.[address], target.format);
}

const hasCellValue = (input: CellInput | undefined, result: CellValue | undefined) =>
  (input !== null && input !== undefined && input !== '') ||
  (result !== null && result !== undefined);

/** Write each populated cell and any additional independently authored formatting. */
function writeWorksheetCells(
  context: ExportContext,
  place: { sheet: Sheet; output: ExcelJS.Worksheet; values: CellValue[][] },
) {
  const { sheet, values } = place;
  sheet.data.forEach((row, y) =>
    row.forEach((input, x) => {
      if (hasCellValue(input, values[y][x])) writeCell(context, place, { input, x, y });
    }),
  );
  const formatted = new Set([
    ...Object.keys(sheet.style ?? {}),
    ...Object.keys(sheet.formats ?? {}),
  ]);
  for (const address of formatted) {
    const { x, y } = requireDefined(parseSpreadsheetAddress(address));
    const input = sheet.data[y]?.[x];
    if (!hasCellValue(input, values[y]?.[x])) writeCell(context, place, { input, x, y });
  }
}

function checkSheetName(name: string, names: Set<string>) {
  const key = name.toLowerCase();
  if (!name || name.length > 31 || /[[\]:*?/\\]/.test(name) || key === 'history' || names.has(key))
    throw new TypeError('Worksheet names must follow Excel naming rules.');
  names.add(key);
}

/** A merge keeps one value in Excel, while the editor retains its covered inputs for unmerge. */
function warnMergedContents(
  warn: Warn,
  sheet: Sheet,
  area: { x: number; y: number; columns: number; rows: number },
) {
  const endRow = Math.min(sheet.data.length, area.y + area.rows);
  for (let y = area.y; y < endRow; y++) {
    const row = sheet.data[y],
      endColumn = Math.min(row.length, area.x + area.columns);
    for (let x = y === area.y ? area.x + 1 : area.x; x < endColumn; x++) {
      if (hasCellValue(row[x], null))
        warn({
          code: 'merged-cell-content',
          message: 'Excel retains only the upper-left value of a merged range.',
          location: `${sheet.name}!${formatSpreadsheetAddress(x, y)}`,
          disposition: 'not-exported',
        });
    }
  }
}

function writeLayout(context: ExportContext, sheet: Sheet, output: ExcelJS.Worksheet) {
  for (const [address, [columns, rows]] of Object.entries(sheet.mergeCells ?? {})) {
    context.report.mergedRanges++;
    const anchor = requireDefined(parseSpreadsheetAddress(address));
    warnMergedContents(context.warn, sheet, { x: anchor.x, y: anchor.y, columns, rows });
    output.mergeCellsWithoutStyle(anchor.y + 1, anchor.x + 1, anchor.y + rows, anchor.x + columns);
  }
  if (sheet.freezeColumns)
    output.views = [{ state: 'frozen', xSplit: sheet.freezeColumns, ySplit: 0 }];
}

function writeWorksheet(
  context: ExportContext,
  document: ExcelJS.Workbook,
  { sheet, values }: { sheet: Sheet; values: CellValue[][] },
) {
  const output = document.addWorksheet(sheet.name);
  sheet.columns?.forEach((column, x) => {
    output.getColumn(x + 1).width = Math.max(1, ((column.width ?? 100) - 5) / 7);
  });
  for (const [row, geometry] of Object.entries(sheet.rows ?? {}))
    output.getRow(Number(row) + 1).height = (geometry.height * 3) / 4;
  writeWorksheetCells(context, { sheet, output, values });
  writeLayout(context, sheet, output);
}

/** Captured-result export with explicit grouped losses; no live resolver is available. */
export async function exportXlsxWithReport(
  workbook: Workbook,
  result: CalculationResult,
  options: { formulaCapabilities?: ExcelFormulaCapabilities } = {},
): Promise<XlsxExport> {
  const functions = hostFunctionMap(validateFormulaCapabilities(options.formulaCapabilities));
  const warnings = createWarnings('stored-value');
  const report: XlsxReport = {
    worksheets: workbook.worksheets.length,
    cells: 0,
    formulas: 0,
    mergedRanges: 0,
    warnings: [],
  };
  assertWorkbook(workbook, { maxCells: 250000, maxWorksheets: 200 });
  assertCalculationResult(result, workbook);
  const document = new ExcelJS.Workbook(),
    names = new Set<string>();
  const sheetNames = new Map(workbook.worksheets.map(({ name }) => [worksheetNameKey(name), name]));
  const formulaText: FormulaTextRepairs = new Map();
  const context = {
    warn: warnings.warn,
    report,
    result,
    functions,
    sheetNames,
    formulaText,
    style: createStyleWriter(),
  };
  workbook.worksheets.forEach((sheet, index) => {
    checkSheetName(sheet.name, names);
    writeWorksheet(context, document, { sheet, values: result.worksheets[index].values });
  });
  const bytes = await writeManualWorkbook(document, formulaText);
  report.warnings = warnings.list();
  return { bytes, report };
}
