import { parseSpreadsheetAddress } from '../model/spreadsheet-addressing.js';
import { addWarningLocation } from './warnings.js';
import { readXlsxXml } from './xlsx-xml.js';

const TEXT = { kind: 'text' } as const;
export type XmlCellValue = typeof TEXT | { kind: 'number' | 'iso-date'; lexeme: string };

export interface WorksheetXml {
  rows: number[];
  cells: Map<string, XmlCellValue | undefined>;
  features: Set<string>;
  hyperlinks: { count: number; locations: string[] };
}

interface CellXml {
  address: string;
  type: string;
  explicitText: boolean;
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
function openCellValue(cell: CellXml, name: string): boolean {
  if (name === 'f') cell.type = 'formula';
  if ((name === 'is' && cell.type === 'inlineStr') || (name === 'v' && cell.type === 'str'))
    cell.explicitText = true;
  if (name !== 'v' || (cell.type !== 'n' && cell.type !== 'd')) return false;
  cell.value = '';
  return true;
}

function xmlValue(cell: CellXml): XmlCellValue | undefined {
  if (cell.explicitText) return TEXT;
  if (cell.type === 'd' && cell.value) return { kind: 'iso-date', lexeme: cell.value };
  const lexeme = cell.value?.trim();
  return cell.type === 'n' && lexeme ? { kind: 'number', lexeme } : undefined;
}

/** Track explicit cells and geometry and retain authored number and ISO date lexemes. */
export function readWorksheetXml(bytes: Uint8Array, cellLimit: number): WorksheetXml {
  const rows: number[] = [],
    cells: WorksheetXml['cells'] = new Map(),
    features = new Set<string>(),
    hyperlinks: WorksheetXml['hyperlinks'] = { count: 0, locations: [] };
  let section: string | undefined;
  let cell: CellXml | undefined;
  let readingValue = false;
  readXlsxXml(bytes, {
    open(name, attributes, depth) {
      if (depth === 2) {
        features.add(name);
        section = name;
      }
      if (section === 'hyperlinks' && depth === 3 && name === 'hyperlink') {
        hyperlinks.count++;
        addWarningLocation(hyperlinks.locations, attributes.ref);
      }
      if (section !== 'sheetData') return;
      if (depth === 3 && name === 'row') {
        const row = rowWithGeometry(attributes);
        if (row !== undefined) rows.push(row);
      }
      if (depth === 4 && name === 'c') {
        if (cells.size >= cellLimit) throw new RangeError('XLSX exceeds the stored cell limit.');
        cell = readCell(attributes.r, attributes.t, cells);
      }
      if (depth === 5 && cell) readingValue = openCellValue(cell, name);
    },
    close(depth) {
      if (depth === 5) readingValue = false;
      if (depth === 4 && cell) {
        cells.set(cell.address, xmlValue(cell));
        cell = undefined;
      }
    },
    text(value) {
      if (readingValue && cell) cell.value = (cell.value ?? '') + value;
    },
  });
  return { rows, cells, features, hyperlinks };
}
