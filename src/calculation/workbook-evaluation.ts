import { isObject, isString } from '../model/decoding.js';
import { worksheetCalculationExtent } from '../model/extent.js';
import { type FormulaNode, parseFormula } from '../model/formula-parser.js';
import {
  formatSpreadsheetAddress,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
} from '../model/spreadsheet-addressing.js';
import { type CellInput, type Workbook, worksheetNameKey } from '../model/workbook.js';
import { calculationCellKey } from './calculation-cell-key.js';
import {
  authoredValue,
  CAPTURE_LIMITS,
  type CellContext,
  type CellPosition,
  errorValueOf,
  formulaOperandKey,
  isFormula,
  keyFor,
  memoFor,
  withUnitFormat,
} from './cell-evaluation.js';
import { type Coercion, createCoercion } from './coercion.js';
import type {
  CalculationContext,
  CalculationDependencies,
  CalculationOptions,
  FormulaCellContext,
  FormulaHost,
  ResolvedFormulaOperand,
} from './evaluator.js';
import { evaluateNode } from './formula-evaluation.js';
import { FormulaStack } from './formula-stack.js';
import type { Arithmetic, Value } from './function-call.js';
import { createQuantityArithmetic } from './units.js';
import { CalculationError, type CellValue, errorValue } from './values.js';

/** A formula being evaluated: the cell that holds it, and how deep the evaluation has gone. */
export interface Frame extends CellPosition {
  depth: number;
  /** Read a single-cell reference with range semantics for a conditional aggregate. */
  rangeArgument?: boolean;
}
/** How many cells one formula has addressed; a formula may address 10,000 in all. */
interface ReadBudget {
  used: number;
  charged: WeakSet<FormulaNode>;
  exhausted: boolean;
}
/** How far a formula has read a range, so a suspended read resumes where it stopped. */
interface RangeState {
  rows: CellValue[][];
  index: number;
}

/**
 * Thrown when a formula reads a formula cell that is not calculated yet; `ensureCell` calculates
 * that cell and resumes. Not an `Error`, so throwing it captures no stack.
 */
/** Thrown to evaluate a dependency first; marked so that no thrown value from elsewhere matches. */
const NEED_CELL = Symbol('need cell');
interface NeedCell {
  readonly [NEED_CELL]: true;
  readonly cell: CellPosition;
}

function isNeedCell<T>(value: T): value is T & NeedCell {
  return isObject(value) && NEED_CELL in value;
}

const outOfGrid = ({ x, y }: CellPosition) =>
  !Number.isSafeInteger(x) ||
  !Number.isSafeInteger(y) ||
  x < 0 ||
  y < 0 ||
  x > MAX_COLUMN_INDEX ||
  y > MAX_ROW_INDEX;

function calculationLimits(options: CalculationOptions) {
  const maxOperations = options.maxOperations ?? 2_000_000,
    maxDepth = options.maxDepth ?? 128;
  const valid =
    Number.isInteger(maxOperations) &&
    maxOperations >= 1 &&
    maxOperations <= 10_000_000 &&
    Number.isInteger(maxDepth) &&
    maxDepth >= 1 &&
    maxDepth <= 512;
  if (!valid) throw new RangeError('Invalid calculation limits.');
  return { maxOperations, maxDepth };
}

/** The state of one `calculateWorkbook` pass: values, dependencies, memos and budgets. */
export class WorkbookEvaluation implements CellContext {
  readonly math: Arithmetic;
  readonly values: Coercion;
  readonly maxOperations: number;
  readonly maxDepth: number;
  readonly operands: CalculationContext['operands'] = {};
  readonly readBudgets = new Map<string, ReadBudget>();
  readonly rangeMemos = new Map<string, WeakMap<FormulaNode, RangeState>>();
  operations = 0;
  private capturedCount = 0;
  /** One captured clock value per pass for TODAY and NOW. */
  clock: Record<string, string> | undefined;
  private readonly cellDependencies = new Map<string, Set<string>>();
  private readonly extentDependencies = new Map<string, Set<string>>();
  private readonly cache = new Map<string, CellValue>();
  private readonly stack = new FormulaStack();
  private readonly parsed = new Map<string, FormulaNode>();
  private readonly cellMemos = new Map<string, WeakMap<FormulaNode, Value>>();
  private readonly extents = new Map<number, { columns: number; rows: number }>();
  private readonly sheetIndexes: Map<string, number>;

  constructor(
    readonly workbook: Workbook,
    readonly options: CalculationOptions,
    readonly host: FormulaHost,
  ) {
    this.math = createQuantityArithmetic(options);
    this.values = createCoercion(this.math);
    this.sheetIndexes = new Map(
      workbook.worksheets.map((sheet, index) => [worksheetNameKey(sheet.name), index]),
    );
    ({ maxOperations: this.maxOperations, maxDepth: this.maxDepth } = calculationLimits(options));
  }

  tick(depth: number): void {
    if (++this.operations > this.maxOperations || depth > this.maxDepth)
      throw new CalculationError('#LIMIT!');
  }

  cellInput({ sheet, x, y }: CellPosition): CellInput {
    return this.workbook.worksheets[sheet]?.data[y]?.[x] ?? null;
  }

  resolveSheet(name: string | null, current: number): number {
    if (name === null) return current;
    const target = this.sheetIndexes.get(worksheetNameKey(name));
    if (target === undefined) throw new CalculationError('#REF!');
    return target;
  }

  formulaContext(cell: CellPosition): FormulaCellContext {
    return {
      sheetId: this.workbook.worksheets[cell.sheet].id,
      x: cell.x,
      y: cell.y,
      formula: String(this.cellInput(cell) ?? ''),
    };
  }

  rememberRead(reader: CellPosition, target: CellPosition): void {
    const key = keyFor(reader);
    let reads = this.cellDependencies.get(key);
    if (!reads) {
      reads = new Set();
      this.cellDependencies.set(key, reads);
    }
    reads.add(keyFor(target));
  }

  rememberExtent(reader: CellPosition, sheetId: string): void {
    const key = keyFor(reader),
      sheets = this.extentDependencies.get(key) ?? new Set<string>();
    sheets.add(sheetId);
    this.extentDependencies.set(key, sheets);
  }

  /** The workbook does not change during a calculation, so each sheet's extent is read once. */
  calculationExtent(sheet: number) {
    let extent = this.extents.get(sheet);
    if (!extent) {
      extent = worksheetCalculationExtent(this.workbook.worksheets[sheet]);
      this.extents.set(sheet, extent);
    }
    return extent;
  }

  read(target: CellPosition, depth: number): CellValue {
    this.tick(depth);
    if (outOfGrid(target)) return errorValue('#REF!');
    const key = keyFor(target);
    // An empty cell's value is null; a cell not yet calculated has no entry.
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;
    this.stack.rejectCycle(key);
    // A value cell reads nothing, so it is calculated in place instead of suspending the reader.
    if (!isFormula(this.cellInput(target))) return this.evaluateCell(target, 0);
    // eslint-disable-next-line @typescript-eslint/only-throw-error -- a suspension signal, not a failure: an Error would capture a stack on every suspended read
    throw { [NEED_CELL]: true, cell: target } satisfies NeedCell;
  }

  /** Calculates a cell, first calculating every formula cell it reads, without recursion. */
  ensureCell(cell: CellPosition): CellValue {
    const key = keyFor(cell);
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;
    if (!isFormula(this.cellInput(cell))) return this.evaluateCell(cell, 0);
    this.stack.push(cell);
    try {
      this.evaluateStack();
      // SAFETY: evaluateStack calculates and caches every cell on the stack, this one included.
      return this.cache.get(key) as CellValue;
    } finally {
      while (this.stack.current) this.releaseCell(this.stack.current.key);
    }
  }

  private evaluateStack(): void {
    while (this.stack.current) {
      const current = this.stack.current;
      try {
        if (!current.cyclic) this.evaluateCell(current.cell, 0);
        if (current.cyclic) this.cache.set(current.key, errorValue('#CYCLE!'));
        this.releaseCell(current.key);
      } catch (error) {
        if (!isNeedCell(error)) throw error;
        this.stack.push(error.cell);
      }
    }
  }

  private releaseCell(key: string): void {
    this.cellMemos.delete(key);
    this.rangeMemos.delete(key);
    this.readBudgets.delete(key);
    this.stack.pop();
  }

  evaluateCell(cell: CellPosition, depth: number): CellValue {
    this.tick(depth);
    const key = keyFor(cell);
    let result: CellValue;
    try {
      const input = this.cellInput(cell);
      const value = this.inputValue(cell, { input, depth });
      const literalText = isString(input) && input.startsWith("'") && isString(value);
      result = literalText ? value : withUnitFormat(this, cell, value);
    } catch (error) {
      if (isNeedCell(error)) throw error;
      result = errorValueOf(error);
    }
    if (this.readBudgets.get(key)?.exhausted || this.operations > this.maxOperations)
      result = errorValue('#LIMIT!');
    this.cache.set(key, result);
    return result;
  }

  evaluate(node: FormulaNode, frame: Frame): Value {
    const memo = memoFor(this.cellMemos, keyFor(frame));
    // SAFETY: has() just found the node, and a memo stores only evaluated values.
    if (memo.has(node)) return memo.get(node) as Value;
    const value = evaluateNode(this, node, frame);
    memo.set(node, value);
    return value;
  }

  rememberOperand(
    node: FormulaNode,
    cell: CellPosition,
    operand: { name: string; value: CellValue },
  ) {
    if (!node.span) return;
    const sheetId = this.workbook.worksheets[cell.sheet].id;
    const key = formulaOperandKey({ sheetId, x: cell.x, y: cell.y }, node.span);
    const formula = String(this.cellInput(cell) ?? '').trimStart();
    const fresh = !Object.hasOwn(this.operands, key);
    if (
      operand.name.length > CAPTURE_LIMITS.nameLength ||
      formula.length > CAPTURE_LIMITS.formulaLength ||
      (fresh && this.capturedCount >= CAPTURE_LIMITS.operands)
    )
      throw new CalculationError('#LIMIT!');
    const captured: ResolvedFormulaOperand = {
      formula,
      name: operand.name,
      value: structuredClone(operand.value),
    };
    if (this.host.hostContext !== undefined)
      captured.hostContext = structuredClone(this.host.hostContext);
    this.operands[key] = captured;
    if (fresh) this.capturedCount++;
  }

  dependencies(): CalculationDependencies {
    const publicKey = (key: string) => {
      const [sheet, x, y] = key.split(':').map(Number);
      return calculationCellKey(this.workbook.worksheets[sheet].id, x, y);
    };
    const extents = [...this.extentDependencies];
    const dependencies: CalculationDependencies = {
      cells: Object.fromEntries(
        [...this.cellDependencies].map(([key, reads]) => [
          publicKey(key),
          [...reads].map(publicKey),
        ]),
      ),
    };
    if (extents.length)
      dependencies.extents = Object.fromEntries(
        extents.map(([key, sheets]) => [publicKey(key), [...sheets]]),
      );
    if (this.operations <= this.maxOperations) dependencies.scope = 'formulas';
    return dependencies;
  }

  private inputValue(
    cell: CellPosition,
    { input, depth }: { input: CellInput; depth: number },
  ): CellValue {
    if (isFormula(input)) return this.formulaValue(cell, { input, depth });
    const canonical =
      this.workbook.worksheets[cell.sheet].inputValues?.[formatSpreadsheetAddress(cell.x, cell.y)];
    return authoredValue(this, input, canonical);
  }

  private formulaValue(cell: CellPosition, { input, depth }: { input: string; depth: number }) {
    const key = keyFor(cell);
    if (!this.cellDependencies.has(key)) this.cellDependencies.set(key, new Set());
    const formula = input.trimStart().slice(1);
    let tree = this.parsed.get(formula);
    if (!tree) {
      tree = parseFormula(formula);
      this.parsed.set(formula, tree);
    }
    return this.values.scalar(this.evaluate(tree, { ...cell, depth: depth + 1 }));
  }
}
