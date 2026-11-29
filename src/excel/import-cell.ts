import ExcelJS from 'exceljs';
import { isFormula, isNumericInputText } from '../calculation/cell-evaluation.js';
import { formatCellValue } from '../calculation/format.js';
import type { Arithmetic } from '../calculation/rational.js';
import { serializeCellStyle } from '../model/editing.js';
import { DEFAULT_WORKBOOK_LIMITS } from '../model/limits.js';
import { requireDefined } from '../model/require-defined.js';
import type { CellFormat } from '../model/review.js';
import type { CellInput, Worksheet } from '../model/workbook.js';
import { borderStroke, SIDES } from './borders.js';
import type { WorkbookColors } from './colors.js';
import type { XlsxReport, XlsxWarning } from './contracts.js';
import { importFormula, sourceFormula } from './import-formula.js';
import { decodeExcelText } from './string-value.js';
import { importCellStyle, type importNumberFormat } from './styles.js';
import type { ReportedWarning } from './warnings.js';
import type { XmlCellValue } from './worksheet-xml.js';

/** What every part of one import shares: its warnings, counts and conversion settings. */
export interface ImportContext {
  warn(warning: ReportedWarning | XlsxWarning): void;
  report: XlsxReport;
  numberFormat: typeof importNumberFormat;
  colors: WorkbookColors;
  arithmetic: Arithmetic;
  /** Whether the workbook counts dates from 1904, so date serials shift by 1462 days. */
  date1904: boolean;
  external: ReadonlyMap<string, unknown>;
}

function authoredNumber(context: ImportContext, number: string, format: CellFormat | null) {
  if (!context.date1904 || !format || !['date', 'datetime'].includes(format.kind)) return number;
  const { arithmetic } = context;
  return formatCellValue(arithmetic.add(arithmetic.parse(number), arithmetic.parse('1462')), {
    significantDigits: 10000,
    notation: 'decimal',
  });
}

type ObjectValue = Exclude<ExcelJS.CellValue, null | undefined | string | number | boolean | Date>;

function objectValue(
  context: ImportContext,
  value: ObjectValue,
  { cell, location }: { cell: ExcelJS.Cell; location: string },
): string {
  if ('richText' in value) {
    context.warn({ code: 'rich-text', message: 'Rich text becomes plain text.', location });
    return value.richText.map((part) => part.text).join('');
  }
  if ('error' in value) {
    context.warn({
      code: 'static-error',
      message:
        'A stored Excel error becomes text because the workbook stores only authored inputs.',
      location,
    });
    return value.error;
  }
  return cell.text;
}

interface CellPlace {
  location: string;
  format: CellFormat | null;
}

/** Preserve Excel text when its spelling would be interpreted as a different authored type. */
function literalText(value: string, format: CellFormat | null) {
  return value === '' ||
    value.startsWith("'") ||
    isFormula(value) ||
    isNumericInputText(value) ||
    format?.kind === 'unit'
    ? "'" + value
    : value;
}

/** ExcelJS decodes shared and rich strings. Its ordinary inline strings still contain XLSX escapes. */
function excelCellValue(
  context: ImportContext,
  cell: ExcelJS.Cell,
  { location, format, inline }: CellPlace & { inline: boolean },
): CellInput {
  const value = cell.value ?? (inline ? '' : null);
  if (typeof value === 'number' || value instanceof Date)
    throw new TypeError(`${location}: numeric cell has no exact XML value.`);
  if (typeof value === 'object' && value !== null)
    return literalText(objectValue(context, value, { cell, location }), format);
  if (typeof value === 'string')
    return literalText(inline ? decodeExcelText(value) : value, format);
  return value;
}

function cellValue(
  context: ImportContext,
  { cell, sourceValue }: { cell: ExcelJS.Cell; sourceValue: XmlCellValue | undefined },
  { location, format }: CellPlace,
): CellInput {
  const formula = sourceFormula(cell);
  if (formula) return importFormula(context, formula, location);
  if (sourceValue?.kind === 'iso-date') {
    context.warn({
      code: 'iso-date-text',
      message: 'The ISO date is stored as literal text with its original spelling.',
      disposition: 'stored-value',
      location,
    });
    return literalText(sourceValue.lexeme, null);
  }
  if (sourceValue?.kind === 'number') {
    const number = sourceValue.lexeme;
    if (!isNumericInputText(number)) throw new TypeError(`${location}: invalid numeric cell.`);
    return authoredNumber(context, number, format);
  }
  if (sourceValue?.kind === 'scalar-text')
    return literalText(decodeExcelText(sourceValue.lexeme), format);
  return excelCellValue(context, cell, {
    location,
    format,
    inline: sourceValue?.kind === 'inline-text',
  });
}

/** Errors and booleans center, authored numbers align right and everything else left. */
function defaultAlignment(type: ExcelJS.ValueType, sourceValue: XmlCellValue | undefined): string {
  if (type === ExcelJS.ValueType.Boolean || type === ExcelJS.ValueType.Error) return 'center';
  return sourceValue?.kind === 'number' ? 'right' : 'left';
}

function cellWarnings(context: ImportContext, cell: ExcelJS.Cell, place: CellPlace) {
  const { location } = place;
  const warn = (code: string, message: string) => context.warn({ code, message, location });
  if (cell.note) warn('note', 'Excel notes and comments are not imported.');
  if (cell.fill?.type === 'pattern' && !['solid', 'none'].includes(cell.fill.pattern))
    warn('pattern-fill', 'Pattern fills are not imported.');
  if (cell.fill?.type === 'gradient') warn('gradient-fill', 'Gradient fills are omitted.');
  if (cell.alignment?.shrinkToFit) warn('shrink-to-fit', 'Shrink-to-fit text is omitted.');
  if (cell.border?.diagonal?.style) warn('diagonal-border', 'Diagonal borders are omitted.');
  if (cell.alignment?.textRotation) warn('rotated-text', 'Text rotation is not imported.');
  if (
    SIDES.some((side) => {
      const style = cell.border?.[side]?.style;
      return style && !borderStroke(style);
    })
  )
    warn('border-style', 'Unsupported Excel border strokes become thin solid lines.');
}

function legendWarning(context: ImportContext, value: CellInput, location: string) {
  if (typeof value === 'string' && /\b(?:ITAR|EAR99|ECCN|EXPORT CONTROLLED)\b/i.test(value))
    context.warn({
      code: 'export-control-legend',
      message: 'Export-control text is retained; set the document marking in the host application.',
      location,
    });
}

/** A value, unlike independent cell formatting, expands the authored rows and has a contributor. */
function storeImportedValue(
  context: ImportContext,
  sheet: Worksheet,
  {
    value,
    x,
    y,
    address,
    location,
  }: { value: Exclude<CellInput, null>; x: number; y: number; address: string; location: string },
) {
  if (typeof value === 'string' && value.length > DEFAULT_WORKBOOK_LIMITS.maxCellLength)
    throw new RangeError(`${location}: cell exceeds the workbook text limit.`);
  while (sheet.data.length <= y) sheet.data.push([]);
  const values = sheet.data[y];
  while (values.length <= x) values.push(null);
  values[x] = value;
  requireDefined(sheet.cellProvenance)[address] = {
    actor: { id: 'system', name: 'System' },
    source: 'system',
  };
  context.report.cells++;
  legendWarning(context, value, location);
}

/** Get the authored format and report any Excel mask features that were lost. */
function readCellFormat(
  context: ImportContext,
  numFmt: string | undefined,
  { sourceValue, location }: { sourceValue: XmlCellValue | undefined; location: string },
) {
  // ISO dates retain their source text, including fractional seconds and timezone offsets.
  const { format, lossy } = context.numberFormat(sourceValue?.kind === 'iso-date' ? '@' : numFmt);
  if (!format || lossy)
    context.warn({
      code: `number-format:${numFmt}`,
      message: format
        ? 'Excel number format modifiers are omitted from its editor format.'
        : 'Unsupported number format falls back to General.',
      location,
    });
  return format;
}

/** Imports one cell's value, number format and style into the worksheet. */
export function importCell(
  context: ImportContext,
  sheet: Worksheet,
  {
    cell,
    address,
    x,
    y,
    sourceValue,
  }: {
    cell: ExcelJS.Cell;
    address: string;
    x: number;
    y: number;
    sourceValue: XmlCellValue | undefined;
  },
) {
  const covered = cell.isMerged && cell.master.address !== cell.address;
  const location = `${sheet.name}!${address}`;
  if (sourceValue?.kind === 'array-formula')
    context.warn({
      code: 'array-formula-range',
      message:
        'Only the anchor retains its formula. Other stored cells in the Excel array range become independent values.',
      location: `${sheet.name}!${sourceValue.range}`,
    });
  const format = readCellFormat(context, cell.numFmt, { sourceValue, location });
  if (format && (format.kind !== 'general' || format.locale))
    requireDefined(sheet.formats)[address] = { ...format };
  const place = { location, format };
  const value = covered ? null : cellValue(context, { cell, sourceValue }, place);
  const style = importCellStyle(cell.style, context.colors);
  if (value !== null && !cell.alignment?.horizontal)
    style['text-align'] = defaultAlignment(cell.type, sourceValue);
  if (Object.keys(style).length) requireDefined(sheet.style)[address] = serializeCellStyle(style);
  cellWarnings(context, cell, place);
  if (value !== null) storeImportedValue(context, sheet, { value, x, y, address, location });
}
