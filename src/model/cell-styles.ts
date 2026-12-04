import type { WorkbookIdFactory } from './extent.js';
import type { CellFormat } from './review.js';
import { copyWorkbook, type Workbook } from './workbook.js';
import { finishWorksheetEdit } from './workbook-validation.js';

/** A cell's style declarations, by CSS property name. */
export interface CellStyleProperties {
  [property: string]: string;
}

export function parseCellStyle(style: string | undefined): CellStyleProperties {
  const properties: CellStyleProperties = {};
  for (const declaration of style?.split(';') ?? []) {
    const colon = declaration.indexOf(':');
    if (colon >= 0) {
      const key = declaration.slice(0, colon).trim();
      // A repeated shorthand must still override any longhands between its two declarations.
      if (Object.hasOwn(properties, key)) delete properties[key];
      properties[key] = declaration.slice(colon + 1).trim();
    }
  }
  return properties;
}
/** The one spelling of a cell style: `key: value` pairs joined by `; `. */
export function serializeCellStyle(properties: CellStyleProperties): string {
  return Object.entries(properties)
    .map(([key, value]) => `${key}: ${value}`)
    .join('; ');
}
/** Store a cell's style, removing the entry when no property is left. */
export function writeCellStyle(
  styles: Record<string, string>,
  address: string,
  properties: Record<string, string>,
): void {
  const serialized = serializeCellStyle(properties);
  if (serialized) styles[address] = serialized;
  else delete styles[address];
}
export function worksheetOf(workbook: Workbook, sheetId: string) {
  const sheet = workbook.worksheets.find((sheet) => sheet.id === sheetId);
  if (!sheet) throw new RangeError('Unknown worksheet.');
  return sheet;
}
/** Style properties to set (a string) or remove (null), and a number format to set or clear. */
export interface CellFormatting {
  properties: Record<string, string | null>;
  format?: CellFormat | null | undefined;
}

type Patch = CellFormatting['properties'];
/** A style change computed from the cell's current properties rather than given outright. */
function isStyleUpdate(
  change: StyleChange,
): change is Extract<StyleChange, (current: never) => Patch> {
  return typeof change === 'function';
}

export type StyleChange = Patch | ((current: Readonly<Record<string, string>>) => Patch);

/** Apply a uniform patch or derive it from each cell's own style in one workbook edit. */
export function formatSelectedCells(
  workbook: Workbook,
  {
    sheetId,
    cells,
    idFactory,
  }: {
    sheetId: string;
    cells: readonly { address: string }[];
    idFactory?: WorkbookIdFactory | undefined;
  },
  { properties, format }: { properties: StyleChange; format?: CellFormat | null | undefined },
): Workbook {
  const next = copyWorkbook(workbook),
    sheet = worksheetOf(next, sheetId);
  sheet.style = { ...sheet.style };
  sheet.formats = { ...sheet.formats };
  for (const { address } of cells) {
    const style = parseCellStyle(sheet.style[address]);
    const patch = isStyleUpdate(properties) ? properties(style) : properties;
    for (const [property, value] of Object.entries(patch))
      if (value === null) delete style[property];
      else style[property] = value;
    writeCellStyle(sheet.style, address, style);
    if (format === null) delete sheet.formats[address];
    else if (format) {
      const stored = { ...format };
      if (format.kind === 'unit')
        stored.inputUnit =
          sheet.formats[address]?.inputUnit ?? sheet.formats[address]?.unit ?? format.unit;
      sheet.formats[address] = stored;
    }
  }
  return finishWorksheetEdit(next, sheet, idFactory);
}
