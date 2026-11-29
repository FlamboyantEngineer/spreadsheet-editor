/** Catalog functions stored with Excel's future-function prefix (MS-XLSX, 2.2.3). */
const FUTURE = new Set([
  'CEILING.MATH',
  'CEILING.PRECISE',
  'CONCAT',
  'DAYS',
  'FLOOR.MATH',
  'FLOOR.PRECISE',
  'IFNA',
  'IFS',
  'MAXIFS',
  'MINIFS',
  'RANK.AVG',
  'RANK.EQ',
  'STDEV.P',
  'STDEV.S',
  'SWITCH',
  'TEXTJOIN',
  'UNICHAR',
  'UNICODE',
  'VAR.P',
  'VAR.S',
  'XOR',
]);

const ALIASES: Readonly<Record<string, string>> = {
  AVG: 'AVERAGE',
  CEILINGMATH: 'CEILING.MATH',
  CEILINGPRECISE: 'CEILING.PRECISE',
  FLOORMATH: 'FLOOR.MATH',
  FLOORPRECISE: 'FLOOR.PRECISE',
  RANKAVG: 'RANK.AVG',
  RANKEQ: 'RANK.EQ',
  STDEVS: 'STDEV.S',
  VARS: 'VAR.S',
};

export function importedFunctionName(name: string): string {
  const bare = name.startsWith('_XLFN.') ? name.slice(6) : name;
  return FUTURE.has(bare) ? bare : name;
}

export function exportedFunctionName(name: string): string {
  const ordinary = Object.hasOwn(ALIASES, name) ? ALIASES[name] : name;
  return FUTURE.has(ordinary) ? '_xlfn.' + ordinary : ordinary;
}
