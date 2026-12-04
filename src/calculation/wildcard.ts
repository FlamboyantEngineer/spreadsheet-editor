import { isString } from '../model/decoding.js';
import { ownEntry } from '../model/own-entry.js';
import { requireDefined } from '../model/require-defined.js';
import { checked, fail, type FunctionCall } from './function-call.js';
import {
  CalculationError,
  type CellValue,
  FORMULA_ERROR_CODES,
  isError,
  isNumeric,
  valueRepresentation,
} from './values.js';

interface Token {
  character: string;
  wildcard: boolean;
}
interface MatchBuffers {
  next: Uint8Array;
  current: Uint8Array;
}

function tokens(pattern: string): Token[] {
  const result: Token[] = [];
  for (let i = 0; i < pattern.length; i++) {
    const character = pattern[i];
    if (character === '~' && /[~*?]/.test(pattern[i + 1] ?? ''))
      result.push({ character: pattern[++i].toUpperCase(), wildcard: false });
    else
      result.push({
        character: character.toUpperCase(),
        wildcard: character === '*' || character === '?',
      });
  }
  return result;
}

/** One step of the match table: where `token` can start a match, given where the rest can. */
function step(token: Token, text: readonly string[], buffers: MatchBuffers): void {
  const { next, current } = buffers;
  const star = token.wildcard && token.character === '*';
  for (let i = text.length; i >= 0; i--) {
    if (star) current[i] = next[i] || (i < text.length ? current[i + 1] : 0);
    else
      current[i] =
        i < text.length && (token.wildcard || token.character === text[i]) ? next[i + 1] : 0;
  }
  buffers.next = current;
  buffers.current = next;
}

/**
 * Bounded dynamic programming for authored wildcards, never a backtracking regex. A full match
 * returns 0 or -1; otherwise the index of the first match in `text`, or -1.
 */
export function compileWildcard(pattern: string, full = true): (text: string) => number {
  const list = tokens(pattern);
  return (text) => {
    if (pattern.length * (text.length + 1) > 1000000) fail('#LIMIT!');
    const characters = Array.from({ length: text.length }, (_, index) => text[index].toUpperCase());
    const buffers = {
      next: new Uint8Array(text.length + 1),
      current: new Uint8Array(text.length + 1),
    };
    if (!full) buffers.next.fill(1);
    buffers.next[text.length] = 1;
    for (let index = list.length - 1; index >= 0; index--) step(list[index], characters, buffers);
    if (full) return buffers.next[0] ? 0 : -1;
    return buffers.next.findIndex(Boolean);
  };
}

export const hasWildcard = (text: string) => /[*?]|~[~*?]/.test(text);

const COMPARISONS = {
  '=': (order) => order === 0,
  '<>': (order) => order !== 0,
  '<': (order) => order < 0,
  '>': (order) => order > 0,
  '<=': (order) => order <= 0,
  '>=': (order) => order >= 0,
} satisfies Readonly<Record<string, (order: number) => boolean>>;

function criterionTarget(call: FunctionCall, operand: string): CellValue {
  try {
    return call.math.parse(operand);
  } catch (error) {
    if (!(error instanceof CalculationError) || error.code !== '#VALUE!') throw error;
    const upper = operand.toUpperCase();
    return upper === 'TRUE' || upper === 'FALSE' ? upper === 'TRUE' : operand;
  }
}

/** Compiles a COUNTIF-style condition once before visiting its range. */
export function compileCriterion(
  call: FunctionCall,
  condition: CellValue,
): (value: CellValue) => boolean {
  checked(condition);
  if (!isString(condition))
    return (value) => !isError(value) && call.compare(value, condition) === 0;
  const match = /^(<=|>=|<>|=|<|>)(.*)$/.exec(condition),
    operator = match?.[1] ?? '=',
    target = criterionTarget(call, match?.[2] ?? condition);
  const equality = operator === '=' || operator === '<>';
  const upper = isString(target) ? target.toUpperCase() : undefined;
  if (
    equality &&
    isString(target) &&
    !FORMULA_ERROR_CODES.some((code) => code === upper) &&
    hasWildcard(target)
  ) {
    const match = compileWildcard(target);
    return (value) => (isString(value) && match(value) >= 0) === (operator === '=');
  }
  const compare = requireDefined(ownEntry(COMPARISONS, operator), 'a criteria operator');
  if (equality) {
    return (value) =>
      isError(value)
        ? (value.code === upper) === (operator === '=')
        : compare(call.compare(value, target));
  }
  if (isNumeric(target)) return (value) => isNumeric(value) && compare(call.compare(value, target));
  return (value) =>
    valueRepresentation(value) === valueRepresentation(target) &&
    compare(call.compare(value, target));
}
