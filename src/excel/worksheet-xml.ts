import { parseSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import { addWarningLocation } from './warnings.js';
import { readXlsxXml } from './xlsx-xml.js';

const INLINE_TEXT = { kind: 'inline-text' } as const;
export type XmlCellValue =
  | typeof INLINE_TEXT
  | { kind: 'number' | 'iso-date' | 'scalar-text'; lexeme: string }
  | { kind: 'array-formula'; range: string };

export interface WorksheetXml {
  rows: number[];
  merges: string[];
  cells: Map<string, XmlCellValue | undefined>;
  features: Set<string>;
  normalized?: Uint8Array;
  phoneticCells: { count: number; locations: string[] };
  hyperlinks: { count: number; locations: string[] };
}

interface CellXml {
  address: string;
  type: string;
  explicitText: boolean;
  phonetic?: boolean;
  arrayRange?: string;
  value?: string;
}

function readCell(
  address: string,
  type: string | undefined,
  cells: WorksheetXml['cells'],
): CellXml {
  const position =
    /^[A-Z]{1,3}[1-9]\d{0,6}$/.test(address ?? '') && parseSpreadsheetAddress(address);
  if (!position || position.x >= 16384 || position.y >= 1048576 || cells.has(address))
    throw new TypeError('XLSX contains an invalid or duplicate cell address.');
  return { address, type: type ?? 'n', explicitText: false };
}

function rowWithGeometry(attributes: Readonly<Record<string, string>>): number | undefined {
  const row = Number(attributes.r);
  if (!Number.isInteger(row) || row < 1 || row > 1048576)
    throw new TypeError('XLSX contains an invalid row number.');
  return attributes.ht !== undefined || attributes.hidden !== undefined ? row : undefined;
}

/** Determine what the XML contributes beyond ExcelJS's cell view. */
function openCellValue(
  cell: CellXml,
  name: string,
  attributes: Readonly<Record<string, string>>,
): boolean {
  if (name === 'f') {
    cell.type = 'formula';
    const [start, end] = attributes.ref?.split(':') ?? [];
    if (attributes.t === 'array' && end && start !== end) cell.arrayRange = attributes.ref;
  }
  if (name === 'is' && cell.type === 'inlineStr') cell.explicitText = true;
  if (name !== 'v' || !['n', 'd', 'str', 's'].includes(cell.type)) return false;
  cell.value = '';
  return true;
}

function xmlValue(cell: CellXml): XmlCellValue | undefined {
  if (cell.arrayRange) return { kind: 'array-formula', range: cell.arrayRange };
  if (cell.explicitText) return INLINE_TEXT;
  if (cell.type === 'str' && cell.value !== undefined)
    return { kind: 'scalar-text', lexeme: cell.value };
  if (cell.type === 'd' && cell.value) return { kind: 'iso-date', lexeme: cell.value };
  const lexeme = cell.value?.trim();
  return cell.type === 'n' && lexeme ? { kind: 'number', lexeme } : undefined;
}

export function readPhoneticStringIndices(bytes?: Uint8Array) {
  const indices = new Set<number>();
  if (!bytes) return indices;
  let index = -1;
  readXlsxXml(bytes, {
    open(name, _, depth) {
      if (depth === 2 && name === 'si') index++;
      if (depth === 3 && (name === 'rPh' || name === 'phoneticPr')) indices.add(index);
    },
  });
  return indices;
}

function markPhonetic(cell: CellXml, warnings: WorksheetXml['phoneticCells']) {
  if (cell.phonetic) return;
  warnings.count++;
  addWarningLocation(warnings.locations, cell.address);
  cell.phonetic = true;
}

/** ExcelJS loses subsequent cell data when its inline-string reader encounters a phonetic guide. */
function omitPhonetic(
  name: string,
  cell: CellXml | undefined,
  warnings: WorksheetXml['phoneticCells'],
) {
  if (!cell?.explicitText || (name !== 'rPh' && name !== 'phoneticPr')) return;
  markPhonetic(cell, warnings);
  return false as const;
}

/** Track explicit cells and geometry and retain authored number and ISO date lexemes. */
export function readWorksheetXml(
  bytes: Uint8Array,
  cellLimit: number,
  phoneticStrings: ReadonlySet<number>,
): WorksheetXml {
  const rows: number[] = [],
    merges: string[] = [],
    cells: WorksheetXml['cells'] = new Map(),
    features = new Set<string>(),
    phoneticCells: WorksheetXml['phoneticCells'] = { count: 0, locations: [] },
    hyperlinks: WorksheetXml['hyperlinks'] = { count: 0, locations: [] };
  let section: string | undefined;
  let cell: CellXml | undefined;
  let readingValue = false;
  const feature = (name: string, ref: string) => {
    if (section === 'mergeCells' && name === 'mergeCell') merges.push(ref);
    if (section === 'hyperlinks' && name === 'hyperlink') {
      hyperlinks.count++;
      addWarningLocation(hyperlinks.locations, ref);
    }
  };
  const normalized = readXlsxXml(bytes, {
    open(name, attributes, depth) {
      if (depth === 2) {
        features.add(name);
        section = name;
      }
      if (section !== 'sheetData') {
        if (depth === 3) feature(name, attributes.ref);
        return;
      }
      if (depth === 3 && name === 'row') {
        const row = rowWithGeometry(attributes);
        if (row !== undefined) rows.push(row);
      }
      if (depth === 4 && name === 'c') {
        if (cells.size >= cellLimit) throw new RangeError('XLSX exceeds the stored cell limit.');
        cell = readCell(attributes.r, attributes.t, cells);
      }
      if (depth === 6) return omitPhonetic(name, cell, phoneticCells);
      if (depth === 5 && cell) readingValue = openCellValue(cell, name, attributes);
    },
    close(depth) {
      if (depth === 5) readingValue = false;
      if (depth === 4 && cell) {
        if (cell.type === 's' && phoneticStrings.has(Number(cell.value)))
          markPhonetic(cell, phoneticCells);
        cells.set(cell.address, xmlValue(cell));
        cell = undefined;
      }
    },
    text(value) {
      if (readingValue && cell) cell.value = (cell.value ?? '') + value;
    },
  });
  return {
    rows,
    merges,
    cells,
    features,
    hyperlinks,
    phoneticCells,
    ...(normalized && { normalized }),
  };
}
