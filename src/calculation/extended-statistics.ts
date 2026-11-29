import {
  arity,
  checked,
  fail,
  flat,
  type FunctionCall,
  type FunctionImpl,
  matrix,
  number,
  oneOf,
  scalar,
  type Value,
  zeroOf,
} from './function-call.js';
import { keepProvenance } from './quantity-core.js';
import { type CellValue, isNumeric, type NumericValue } from './values.js';
import { compileCriterion } from './wildcard.js';

interface ConditionTest {
  values: CellValue[];
  matches: (value: CellValue) => boolean;
}

function sameShape(left: Value, right: Value): boolean {
  const a = matrix(left),
    b = matrix(right);
  return a.length === b.length && (a[0]?.length ?? 0) === (b[0]?.length ?? 0);
}

/** The value ranges and their conditions, each range as long as the outputs. */
function conditionTests(
  call: FunctionCall,
  pairs: readonly Value[],
  output: Value,
): ConditionTest[] {
  if (pairs.length % 2) fail();
  const tests: ConditionTest[] = [];
  const rows = matrix(output),
    size = rows.length * (rows[0]?.length ?? 0);
  for (let i = 0; i < pairs.length; i += 2) {
    const values = flat(pairs[i]);
    if (values.length !== size || (call.name.endsWith('IFS') && !sameShape(pairs[i], output)))
      fail();
    tests.push({ values, matches: compileCriterion(call, scalar(pairs[i + 1])) });
  }
  return tests;
}

/** Sums, averages or picks the extreme of the selected outputs. */
function combineSelected(call: FunctionCall, selected: readonly CellValue[]) {
  const { name, math } = call;
  selected.forEach(checked);
  const numbers = selected.filter(isNumeric);
  if (name.startsWith('MAX') || name.startsWith('MIN')) {
    const result = numbers.reduce(
      (a, b) => (call.compare(a, b) > 0 === name.startsWith('MAX') ? a : b),
      numbers[0] ?? zeroOf(call),
    );
    return keepProvenance(result, ...numbers);
  }
  return name.startsWith('AVERAGE')
    ? math.average(numbers)
    : numbers.reduce(math.add, zeroOf(call));
}

/** COUNTIF, SUMIF, AVERAGEIF and their several-condition forms, MAXIFS and MINIFS. */
function conditional(call: FunctionCall) {
  const { name, args } = call;
  const single = !name.endsWith('IFS'),
    count = name.startsWith('COUNT');
  if (single) arity(call, 2, count ? 2 : 3);
  else arity(call, count ? 2 : 3, 255);
  const output = single ? (args[2] ?? args[0]) : args[0],
    outputs = flat(output),
    pairs = single ? args.slice(0, 2) : args.slice(count ? 0 : 1);
  const tests = conditionTests(call, pairs, output);
  const selected = outputs.filter((_, index) =>
    tests.every(({ values, matches }) => matches(values[index])),
  );
  return count ? call.math.parse(String(selected.length)) : combineSelected(call, selected);
}

function sumProduct(call: FunctionCall) {
  arity(call, 1, 255);
  const { math } = call;
  const ranges = call.args.map(flat),
    size = ranges[0].length;
  if (call.args.some((arg) => !sameShape(arg, call.args[0]))) fail();
  let sum = zeroOf(call);
  for (let i = 0; i < size; i++)
    sum = math.add(
      sum,
      ranges.reduce((product, range) => {
        const value = checked(range[i]);
        return math.multiply(product, isNumeric(value) ? value : zeroOf(call));
      }, oneOf(call)),
    );
  return sum;
}

function sortedNumbers(call: FunctionCall, values: ReturnType<typeof flat>): NumericValue[] {
  const numbers = values.map(checked).filter(isNumeric).sort(call.compare);
  if (!numbers.length) fail('#NUM!');
  return numbers;
}

function median(call: FunctionCall) {
  arity(call, 1, 255);
  const values = sortedNumbers(call, call.args.flatMap(flat));
  const mid = Math.floor(values.length / 2);
  const result =
    values.length % 2 ? values[mid] : call.math.average([values[mid - 1], values[mid]]);
  return keepProvenance(result, ...values);
}

function kth(call: FunctionCall) {
  arity(call, 2);
  const values = sortedNumbers(call, flat(call.args[0]));
  const position = number(call, call.args[1]);
  const k = call.math.integer(position, 1, values.length);
  return keepProvenance(
    values[call.name === 'SMALL' ? k - 1 : values.length - k],
    position,
    ...values,
  );
}

function rank(call: FunctionCall) {
  arity(call, 2, 3);
  const { args, math } = call;
  const values = sortedNumbers(call, flat(args[1]));
  const target = number(call, args[0]),
    order = args[2] === undefined ? zeroOf(call) : number(call, args[2]),
    ascending = order.numerator !== '0';
  const positions = values
    .map((value, index) =>
      call.compare(value, target) === 0 ? (ascending ? index + 1 : values.length - index) : 0,
    )
    .filter(Boolean);
  if (!positions.length) fail('#N/A');
  const result =
    call.name === 'RANKAVG'
      ? math.divide(
          math.parse(String(positions.reduce((a, b) => a + b, 0))),
          math.parse(String(positions.length)),
        )
      : math.parse(String(Math.min(...positions)));
  return keepProvenance(result, target, order, ...values);
}

export const STATISTICS_FUNCTIONS: Readonly<Record<string, FunctionImpl>> = {
  COUNTIF: conditional,
  SUMIF: conditional,
  AVERAGEIF: conditional,
  COUNTIFS: conditional,
  SUMIFS: conditional,
  AVERAGEIFS: conditional,
  MAXIFS: conditional,
  MINIFS: conditional,
  SUMPRODUCT: sumProduct,
  MEDIAN: median,
  LARGE: kth,
  SMALL: kth,
  RANK: rank,
  RANKAVG: rank,
  RANKEQ: rank,
};

/** Conditional aggregates inspect error cells as data before deciding which outputs to include. */
export const isConditionalAggregate = (name: string) => STATISTICS_FUNCTIONS[name] === conditional;
