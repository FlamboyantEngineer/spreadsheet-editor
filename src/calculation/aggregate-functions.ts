import { type EagerCall, type EagerFunction, requireArity } from './builtin-call.js';
import { keepProvenance } from './quantity-core.js';
import {
  CalculationError,
  type CellValue,
  isError,
  isNumeric,
  type NumericValue,
} from './values.js';

/** A value typed directly as an argument, as a number; COUNT skips one that does not convert. */
function converted(call: EagerCall, value: CellValue): NumericValue | undefined {
  try {
    return call.evaluation.values.numeric(value);
  } catch (error) {
    if (call.name !== 'COUNT') throw error;
    return undefined;
  }
}

/**
 * The numbers one argument gives an aggregate. Numbers in references always count; other values
 * typed directly as arguments are converted.
 */
function argumentNumbers(call: EagerCall, index: number): NumericValue[] {
  const arg = call.args[index];
  const direct =
    !['reference', 'lines'].includes(call.node.args[index].kind) && !Array.isArray(arg);
  const values: NumericValue[] = [];
  for (const value of call.evaluation.values.flattened([arg])) {
    if (isNumeric(value)) values.push(value);
    else if (direct && value !== null && !isError(value)) {
      const number = converted(call, value);
      if (number) values.push(number);
    }
  }
  return values;
}

const numbers = (call: EagerCall) => call.args.flatMap((_, index) => argumentNumbers(call, index));

/** Requires one argument or more (SUM takes none), with no error values. */
function prepare(call: EagerCall): NumericValue[] {
  requireArity(call, call.name === 'SUM' ? 0 : 1, 255);
  call.evaluation.values.flattened(call.args).forEach(call.evaluation.values.checked);
  return numbers(call);
}

const count: EagerFunction = (call) => {
  requireArity(call, 1, 255);
  const { math } = call.evaluation;
  if (call.name === 'COUNT') return math.parse(String(numbers(call).length));
  const nonEmpty = call.name === 'COUNTA';
  let count = 0;
  for (const value of call.evaluation.values.flattened(call.args)) {
    if (nonEmpty ? value !== null : value === null || value === '') count++;
  }
  return math.parse(String(count));
};

const sum: EagerFunction = (call) => {
  const { math, values } = call.evaluation;
  return prepare(call).reduce(math.add, values.zero);
};
const product: EagerFunction = (call) => {
  const { math, values } = call.evaluation;
  const list = prepare(call);
  return list.length ? list.reduce(math.multiply, values.one) : values.zero;
};
const sumOfSquares: EagerFunction = (call) => {
  const { math, values } = call.evaluation;
  return prepare(call).reduce(
    (total, value) => math.add(total, math.multiply(value, value)),
    values.zero,
  );
};
const average: EagerFunction = (call) => call.evaluation.math.average(prepare(call));

const median: EagerFunction = (call) => {
  const { math } = call.evaluation;
  const values = prepare(call).sort(math.compare);
  if (!values.length) throw new CalculationError('#NUM!');
  const mid = Math.floor(values.length / 2);
  const result = values.length % 2 ? values[mid] : math.average([values[mid - 1], values[mid]]);
  return keepProvenance(result, ...values);
};
const extreme: EagerFunction = (call) => {
  const { math, values } = call.evaluation;
  const list = prepare(call),
    min = call.name === 'MIN';
  const result = list.reduce(
    (a, b) => (math.compare(a, b) > 0 === min ? b : a),
    list[0] ?? values.zero,
  );
  return keepProvenance(result, ...list);
};

/** VAR.S, VAR.P, STDEV.S and STDEV.P; the `.S` forms divide by one less than the count. */
const spread: EagerFunction = (call) => {
  const { math, values } = call.evaluation;
  const list = prepare(call);
  const denominator = list.length - (call.name.endsWith('.S') ? 1 : 0);
  if (denominator <= 0) throw new CalculationError('#DIV/0!');
  const mean = math.average(list);
  const squared = list.reduce((total, value) => {
    const delta = math.subtract(value, mean);
    return math.add(total, math.multiply(delta, delta));
  }, values.zero);
  const variance = math.divide(squared, math.parse(String(denominator)));
  return call.name.startsWith('STDEV') ? math.sqrt(variance) : variance;
};

export const AGGREGATE_FUNCTIONS = {
  SUM: sum,
  PRODUCT: product,
  AVERAGE: average,
  MEDIAN: median,
  MIN: extreme,
  MAX: extreme,
  COUNT: count,
  COUNTA: count,
  COUNTBLANK: count,
  SUMSQ: sumOfSquares,
  'VAR.S': spread,
  'VAR.P': spread,
  'STDEV.S': spread,
  'STDEV.P': spread,
} satisfies Readonly<Record<string, EagerFunction>>;
