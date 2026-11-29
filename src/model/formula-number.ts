const NUMBER_PATTERN = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
const UNIT_ATOM = String.raw`(?:fl oz|[\p{L}µΩ°′″'"]+)(?:\^[+-]?\d+|[²³])?(?![\p{L}\p{N}_.$!]|\s*\()`;
const UNIT_SUFFIX_PATTERN = new RegExp(
  `\\s*(${UNIT_ATOM}(?:(?:\\s*[*/]\\s*|\\s+)${UNIT_ATOM})*)`,
  'uy',
);

/** Reads a numeric token and its optional unit in the same coordinate frame as formula references. */
export function formulaNumberAt(source: string, start: number) {
  NUMBER_PATTERN.lastIndex = start;
  const number = NUMBER_PATTERN.exec(source);
  if (!number) return null;
  const end = NUMBER_PATTERN.lastIndex;
  UNIT_SUFFIX_PATTERN.lastIndex = end;
  const suffix = UNIT_SUFFIX_PATTERN.exec(source);
  if (!suffix || ['TRUE', 'FALSE'].includes(suffix[1].toUpperCase()))
    return { decimal: number[0], end };
  return { decimal: number[0], end: UNIT_SUFFIX_PATTERN.lastIndex, unit: suffix[1] };
}
