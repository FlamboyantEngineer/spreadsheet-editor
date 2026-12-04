import { isBoolean, isObject, isString } from '../model/decoding.js';
import type { Workbook } from '../model/workbook.js';
import { calculationCellKey, parseCalculationCellKey } from './calculation-cell-key.js';
import { CAPTURE_LIMITS, isFormula } from './cell-evaluation.js';
import type {
  CalculationContext,
  CalculationDependencies,
  CalculationResult,
} from './evaluator.js';
import {
  assertJsonValue,
  assertNumericValue,
  type CellValue,
  FORMULA_ERROR_CODES,
} from './values.js';

/** A non-array object; the checks that follow read its fields as candidates. */
const isRecord = <T>(value: T): value is T & object => isObject(value) && !Array.isArray(value);

function validateCell(value: CellValue): void {
  if (value === null || isString(value) || isBoolean(value)) return;
  if (!isObject(value)) throw new TypeError('Invalid calculated cell.');
  if (value.kind === 'error' && FORMULA_ERROR_CODES.some((code) => code === value.code)) return;
  assertNumericValue(value);
}

/** A candidate result: any field may be absent or of another type until checked. */
type ResultCandidate = Partial<CalculationResult>;

function assertWorksheets(result: ResultCandidate, workbook: Workbook): void {
  const outputs = result.worksheets;
  if (
    result.schemaVersion !== 1 ||
    !Array.isArray(outputs) ||
    outputs.length !== workbook.worksheets.length
  )
    throw new TypeError('Invalid result worksheets.');
  workbook.worksheets.forEach((sheet, index) => {
    const output = outputs[index];
    if (
      output?.id !== sheet.id ||
      !Array.isArray(output.values) ||
      output.values.length !== sheet.data.length
    )
      throw new TypeError('Result does not match the workbook.');
    for (const [y, row] of output.values.entries()) {
      if (!Array.isArray(row) || row.length !== sheet.data[y].length)
        throw new TypeError('Result does not match the row.');
      for (const cell of row) validateCell(cell);
    }
  });
}

function assertOperand(operand: CalculationContext['operands'][string]): void {
  if (
    !isObject(operand) ||
    !isString(operand.formula) ||
    operand.formula.length > CAPTURE_LIMITS.formulaLength ||
    !isString(operand.name) ||
    operand.name.length > CAPTURE_LIMITS.nameLength
  )
    throw new TypeError('Invalid captured operand.');
  validateCell(operand.value);
  if (operand.hostContext !== undefined) assertJsonValue(operand.hostContext);
}

function assertContext(context: CalculationContext): void {
  if (
    !isRecord(context) ||
    !isRecord(context.operands) ||
    Object.keys(context.operands).length > CAPTURE_LIMITS.operands
  )
    throw new TypeError('Invalid calculation context.');
  if (context.hostContext !== undefined) assertJsonValue(context.hostContext);
  Object.values(context.operands).forEach(assertOperand);
}

/** Checks a `[sheetId, x, y]` dependency key against the workbook's sheets and the grid. */
function cellKeyCheck(sheets: ReadonlySet<string>) {
  return (key: string) => {
    const tuple = parseCalculationCellKey(key);
    if (!tuple || !sheets.has(tuple[0])) throw new TypeError('Invalid dependency cell key.');
  };
}

function assertExtents(
  extents: CalculationDependencies['extents'],
  { sheets, cellKey }: { sheets: ReadonlySet<string>; cellKey: (key: string) => void },
): void {
  if (!isRecord(extents)) throw new TypeError('Invalid extent dependencies.');
  for (const [key, list] of Object.entries(extents)) {
    cellKey(key);
    if (
      !Array.isArray(list) ||
      list.length > 200 ||
      list.some((sheet) => !isString(sheet) || !sheets.has(sheet))
    )
      throw new TypeError('Invalid extent dependency.');
  }
}

/** A formula-scoped result lets the editor treat every omitted cell as independent. */
function assertFormulaScope(cells: CalculationDependencies['cells'], workbook: Workbook): void {
  let formulas = 0;
  for (const sheet of workbook.worksheets)
    sheet.data.forEach((row, y) =>
      row.forEach((input, x) => {
        if (!isFormula(input)) return;
        formulas++;
        if (!Object.hasOwn(cells, calculationCellKey(sheet.id, x, y)))
          throw new TypeError('Formula dependency scope omits a formula.');
      }),
    );
  if (formulas !== Object.keys(cells).length)
    throw new TypeError('Formula dependency scope includes a value cell.');
}

function assertDependencies(dependencies: CalculationDependencies, workbook: Workbook): void {
  if (
    !isRecord(dependencies) ||
    !isRecord(dependencies.cells) ||
    (dependencies.scope !== undefined && dependencies.scope !== 'formulas')
  )
    throw new TypeError('Invalid calculation dependencies.');
  const sheets = new Set(workbook.worksheets.map((sheet) => sheet.id));
  const cellKey = cellKeyCheck(sheets);
  if (Object.keys(dependencies.cells).length > 250000)
    throw new RangeError('Too many calculation dependencies.');
  for (const [key, reads] of Object.entries(dependencies.cells)) {
    cellKey(key);
    if (!Array.isArray(reads) || reads.length > 10000 || !reads.every(isString))
      throw new TypeError('Invalid dependency reads.');
    for (const read of reads) cellKey(read);
  }
  if (dependencies.scope === 'formulas') assertFormulaScope(dependencies.cells, workbook);
  if (dependencies.extents !== undefined) assertExtents(dependencies.extents, { sheets, cellKey });
}

/** Validates an untrusted calculation result against the workbook it claims to calculate. */
export function assertCalculationResult(
  value: unknown,
  workbook: Workbook,
): asserts value is CalculationResult {
  if (!isObject(value)) throw new TypeError('Invalid calculation response.');
  // A candidate: the checks below validate its worksheets, context and dependencies.
  const result: ResultCandidate = value;
  assertWorksheets(result, workbook);
  if (result.context !== undefined) assertContext(result.context);
  if (result.dependencies !== undefined) assertDependencies(result.dependencies, workbook);
}
