import ExcelJS from 'exceljs';
import { SUPPORTED_FUNCTIONS } from '../calculation/evaluator.js';
import { type FormulaNode, parseFormula } from '../model/formula-parser.js';
import { translateFormulaReferences } from '../model/formula-references.js';
import { parseSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import { importedFunctionName } from './formula-names.js';
import type { ImportContext } from './import-cell.js';

/** Expand a shared follower using the same reference rules as copying a formula in the editor. */
export function sourceFormula(cell: ExcelJS.Cell): string | undefined {
  if (cell.type !== ExcelJS.ValueType.Formula) return undefined;
  const shared = cell.model.sharedFormula;
  if (!shared) return cell.formula;
  const master = cell.worksheet.getCell(shared);
  const from = parseSpreadsheetAddress(shared);
  const to = parseSpreadsheetAddress(cell.address);
  if (!from || !to || !master.formula)
    throw new TypeError(`Missing shared formula master for ${cell.address}.`);
  return translateFormulaReferences('=' + master.formula, to.x - from.x, to.y - from.y).slice(1);
}

const supported = new Set(SUPPORTED_FUNCTIONS);

/** Visit calls in source order so removing storage prefixes leaves every other token unchanged. */
function* calls(node: FormulaNode): Generator<Extract<FormulaNode, { kind: 'call' }>> {
  if (node.kind === 'call') {
    yield node;
    for (const arg of node.args) yield* calls(arg);
  } else if (node.kind === 'binary') {
    yield* calls(node.left);
    yield* calls(node.right);
  } else if (node.kind === 'unary') yield* calls(node.operand);
}

export function importFormula(context: ImportContext, formula: string, location: string): string {
  context.report.formulas++;
  let cursor = 0;
  const parts: string[] = [];
  try {
    for (const call of calls(parseFormula(formula))) {
      const name = importedFunctionName(call.name);
      if (call.span && name !== call.name) {
        parts.push(formula.slice(cursor, call.span.start));
        cursor = call.span.start + call.name.length - name.length;
      }
      if (!supported.has(name) && !context.external.has(name))
        context.warn({
          code: `formula:${name}`,
          message: `${name} is retained but is unavailable in the calculation catalog.`,
          location,
        });
    }
  } catch {
    context.warn({
      code: 'malformed-formula',
      message: 'Formula is retained as authored but cannot be parsed.',
      location,
    });
    return '=' + formula;
  }
  return '=' + parts.join('') + formula.slice(cursor);
}
