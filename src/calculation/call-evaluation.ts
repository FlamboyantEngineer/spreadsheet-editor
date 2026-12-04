import { ownEntry } from '../model/own-entry.js';
import { type CallNode, deeper, hostValue, type LazyCall } from './builtin-call.js';
import { BUILTIN_FUNCTIONS } from './builtin-functions.js';
import { CONTROL_FUNCTIONS } from './control-functions.js';
import { EXTENDED_FUNCTION_TABLE, FUNCTION_ALIASES } from './extended-functions.js';
import { isConditionalAggregate } from './extended-statistics.js';
import type { Value } from './function-call.js';
import { CalculationError, errorValue } from './values.js';
import type { Frame, WorkbookEvaluation } from './workbook-evaluation.js';

const acceptsErrorValue = new Set([
  'COUNT',
  'COUNTA',
  'COUNTBLANK',
  'ISNUMBER',
  'ISTEXT',
  'ISBLANK',
  'ISLOGICAL',
  'ISNONTEXT',
]);

/** Evaluates an argument; counts and type predicates inspect an error argument as a cell value. */
function argument(call: LazyCall, index: number): Value {
  try {
    return call.run(index);
  } catch (error) {
    if (acceptsErrorValue.has(call.name) && error instanceof CalculationError)
      return errorValue(error.code);
    throw error;
  }
}

/** A function the host supplies; its arguments may hold no error. */
function hostFunction(call: LazyCall, args: readonly Value[]): Value {
  const { evaluation, frame, name } = call;
  const values = evaluation.values.flattened(args).map(evaluation.values.checked);
  const value = hostValue(
    evaluation.host.callFunction?.(name, values, evaluation.formulaContext(frame)),
    evaluation.options.maxIntegerDigits,
  );
  evaluation.rememberOperand(call.node, frame, { name, value });
  return value;
}

/**
 * Evaluates a function call: control functions evaluate their own arguments; the others take
 * evaluated arguments and come from the extended catalog, the built-in one, or the host.
 */
export function evaluateCall(evaluation: WorkbookEvaluation, node: CallNode, frame: Frame): Value {
  const authored = node.name.toUpperCase();
  const name = FUNCTION_ALIASES[authored] ?? authored;
  const call: LazyCall = {
    evaluation,
    node,
    frame,
    name,
    run: (index) => {
      const arg = node.args[index];
      const childFrame = deeper(frame);
      if (arg.kind === 'reference' && !arg.end && isConditionalAggregate(name))
        childFrame.rangeArgument = true;
      return evaluation.evaluate(arg, childFrame);
    },
  };
  const control = ownEntry(CONTROL_FUNCTIONS, name);
  if (control) return control(call);
  const args = node.args.map((_, index) => argument(call, index));
  const extended = ownEntry(EXTENDED_FUNCTION_TABLE, name);
  if (extended)
    return extended({
      name,
      args,
      math: evaluation.math,
      compare: evaluation.values.compare,
      options: evaluation.options,
    });
  const builtin = ownEntry(BUILTIN_FUNCTIONS, name);
  if (builtin) return builtin({ ...call, args });
  return hostFunction(call, args);
}
