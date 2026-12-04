import type ExcelJS from 'exceljs';
import { validateNumberFormat } from '../calculation/cell-format.js';
import { resolveUnit } from '../calculation/units.js';
import type { CellStyleProperties } from '../model/cell-styles.js';
import { ownEntry } from '../model/own-entry.js';
import type { CellFormat } from '../model/review.js';
import { borderStroke, exportBorders, SIDES } from './borders.js';
import { argb, excelColor, type WorkbookColors } from './colors.js';

const LOCALE_IDS = {
  'en-US': '409',
  'de-DE': '407',
  'en-GB': '809',
  'fr-FR': '40C',
  'es-ES': 'C0A',
  'it-IT': '410',
  'ja-JP': '411',
  'ko-KR': '412',
  'zh-CN': '804',
  'zh-TW': '404',
  'pt-BR': '416',
  'nl-NL': '413',
  'sv-SE': '41D',
  'da-DK': '406',
  'fi-FI': '40B',
  'nb-NO': '414',
} satisfies Record<string, string>;
const SYMBOL_CURRENCIES = { $: 'USD', '€': 'EUR', '£': 'GBP', '¥': 'JPY' } satisfies Record<
  string,
  string
>;

const LOCALES_BY_ID = new Map(Object.entries(LOCALE_IDS).map(([locale, id]) => [id, locale]));
const IDS_BY_LOCALE = new Map(
  Object.entries(LOCALE_IDS).map(([locale, id]) => [locale.toLowerCase(), id]),
);
function supportedCurrency(symbol: string) {
  if (!symbol) return;
  const currency = ownEntry(SYMBOL_CURRENCIES, symbol) ?? symbol.toUpperCase();
  try {
    validateNumberFormat(undefined, currency);
    return currency;
  } catch {
    return undefined;
  }
}

/** Currency symbols and locale IDs may be recognized independently within the same tag. */
function formatTag(token?: string) {
  const tag = token && /^\[\$([^\]-]*)(?:-([0-9a-f]+))?\]$/i.exec(token);
  if (!tag) return { metadata: {}, lossy: Boolean(token) };
  const symbol = tag[1];
  const currency = supportedCurrency(symbol);
  const id = tag[2]?.replace(/^0+/, '').toUpperCase();
  const locale = id && LOCALES_BY_ID.get(id);
  return {
    metadata: { ...(locale && { locale }), ...(currency && { currency }) },
    lossy: Boolean((symbol && !currency) || (id && !locale)),
  };
}

/** A quoted suffix is a unit format only when the unit registry recognizes it. */
function unitFormat(suffix: string | undefined, decimals: number): CellFormat | undefined {
  if (!suffix) return undefined;
  try {
    resolveUnit(suffix);
    return { kind: 'unit', unit: suffix, inputUnit: suffix, decimals };
  } catch {
    return undefined;
  }
}

/** The currency a body's symbol names: euro, pound or yen, else dollar. */
const symbolCurrency = (body: string) =>
  ownEntry(SYMBOL_CURRENCIES, /[$€£¥]/.exec(body)?.[0] ?? '$');

/** A currency format when the tag names a currency or the body shows a currency symbol. */
function currencyFormat(
  body: string,
  { currency, decimals }: { currency: string | undefined; decimals: number },
): CellFormat | undefined {
  if (!currency && !/[$€£¥]/.test(body)) return undefined;
  return {
    kind: 'currency',
    decimals,
    currency: currency ?? symbolCurrency(body),
  };
}

interface FormatSection {
  pattern: string;
  literal: string | undefined;
  tag?: string;
  hasModifiers: boolean;
  elapsed: boolean;
}

/** The positive/default section. Quoted and escaped text and Excel controls are not field tokens. */
function formatSection(code: string): FormatSection {
  const section: FormatSection = {
    pattern: '',
    literal: undefined,
    hasModifiers: false,
    elapsed: false,
  };
  for (const match of code.matchAll(/"[^"]*"|[\\_*][\s\S]|\[[^\]]*\]|[\s\S]/g)) {
    const token = match[0];
    if (token === ';') {
      section.hasModifiers = true;
      break;
    }
    if (token.startsWith('"')) {
      if (section.literal !== undefined) section.hasModifiers = true;
      section.literal = token.slice(1, -1).trim();
    } else if (token.startsWith('[$')) {
      if (section.tag) section.hasModifiers = true;
      else section.tag = token;
    } else if (token.length > 1) {
      section.hasModifiers = true;
      section.elapsed ||= /^\[(?:hh?|mm?|ss?)\]$/i.test(token);
    } else section.pattern += token;
  }
  return section;
}

/** Excel reads m and mm as minutes directly after hours or before seconds, and as months elsewhere. */
function calendarFormat(body: string): CellFormat | undefined {
  const fields = body.replaceAll(/am\/pm|a\/p/gi, 'h').replaceAll(/(s)\.0+/gi, '$1');
  if (!/^[ymdhs/:.,\s-]+$/i.test(fields) || !/[ymdhs]/i.test(fields)) return undefined;
  const tokens = fields.toLowerCase().match(/y+|m+|d+|h+|s+/g) ?? [];
  const time = /[hs]/i.test(fields);
  const date =
    /[dy]/i.test(fields) ||
    tokens.some(
      (field, i) =>
        field.startsWith('m') &&
        (field.length >= 3 || (!tokens[i - 1]?.startsWith('h') && !tokens[i + 1]?.startsWith('s'))),
    );
  return { kind: time ? (date ? 'datetime' : 'time') : 'date' };
}

/** The format a code's fields describe, before its locale tag is applied. */
function bodyFormat(
  body: string,
  { currency, literal }: { currency?: string; literal?: string },
): CellFormat | null {
  if (body === 'General' || body === '@') return { kind: 'general' };
  if (body === '# ?/?') return { kind: 'fraction' };
  const decimals = Math.min(100, /\.([0#]+)/.exec(body)?.[1].length ?? 0);
  const calendar = calendarFormat(body);
  if (calendar) return calendar;
  if (body.includes('%')) return { kind: 'percent', decimals };
  const quotedSymbol = literal && Object.hasOwn(SYMBOL_CURRENCIES, literal) ? literal : '';
  const priced = currencyFormat(body + quotedSymbol, { currency, decimals });
  if (priced) return priced;
  if (/[eE][+-]/.test(body)) return { kind: 'scientific', decimals };
  return /^[#0.,()\-+\s]+$/.test(body)
    ? (unitFormat(literal, decimals) ?? { kind: 'number', decimals })
    : null;
}

/** Excel's scale commas, optional decimal digits and plain-number grouping exceed the editor preset. */
function numericDisplayLoss(pattern: string, format: CellFormat | null): boolean {
  return (
    /[0#],+(?![,0#])|\.[0#]*#/.test(pattern) || (format?.kind === 'number' && pattern.includes(','))
  );
}

/** An imported number format, and whether the editor's format loses part of Excel's. */
export interface ImportedNumberFormat {
  format: CellFormat | null;
  lossy: boolean;
}

export function importNumberFormat(code: string | undefined): ImportedNumberFormat {
  if (!code || code === 'General' || code === '@')
    return { format: { kind: 'general' }, lossy: false };
  const section = formatSection(code);
  const { metadata, lossy } = formatTag(section.tag);
  const format = section.elapsed
    ? null
    : bodyFormat(section.pattern.trim(), { ...metadata, literal: section.literal });
  return {
    format: format && { ...format, ...metadata },
    lossy:
      lossy ||
      numericDisplayLoss(section.pattern, format) ||
      section.hasModifiers ||
      Boolean(section.literal && format?.kind !== 'unit') ||
      /s\.0+/i.test(section.pattern),
  };
}
/** A workbook generally repeats the same few number masks across many cells. */
export function createNumberFormatReader() {
  const masks = new Map<string | undefined, ReturnType<typeof importNumberFormat>>();
  return (code: string | undefined) => {
    const known = masks.get(code);
    if (known) return known;
    const parsed = importNumberFormat(code);
    masks.set(code, parsed);
    return parsed;
  };
}

/** Excel only has a finite locale-ID vocabulary; unsupported locale metadata is reported, not invented. */
export function numberFormatLoss(format?: CellFormat): string | null {
  if (format?.locale && !IDS_BY_LOCALE.has(format.locale.toLowerCase()))
    return `XLSX cannot retain locale ${format.locale}; its default number-format locale is used.`;
  if (format?.currency && format.kind !== 'currency')
    return 'XLSX only retains currency metadata on a currency number format.';
  if (format && (format.inputUnit || format.expectedDimension || format.quantityKind))
    return 'XLSX does not retain input-unit, expected-dimension or quantity-kind metadata.';
  return null;
}
const FIXED_CODES: Partial<Record<CellFormat['kind'], string>> = {
  general: 'General',
  fraction: '# ?/?',
  date: 'mmm d, yyyy',
  time: 'hh:mm:ss',
  datetime: 'mmm d, yyyy hh:mm:ss',
};

function localePrefix(format: CellFormat): string {
  const locale = IDS_BY_LOCALE.get((format.locale ?? 'en-US').toLowerCase());
  if (format.kind === 'currency') return `[$${format.currency ?? 'USD'}-${locale ?? '409'}]`;
  return format.locale && locale ? `[$-${locale}]` : '';
}

function numberSuffix(format: CellFormat): string {
  if (format.kind === 'percent') return '%';
  if (format.kind === 'scientific') return 'E+00';
  return format.kind === 'unit' ? ` "${format.unit}"` : '';
}

export function exportNumberFormat(format?: CellFormat): string {
  if (!format) return 'General';
  const prefix = localePrefix(format);
  const fixed = FIXED_CODES[format.kind];
  if (fixed) return prefix + fixed;
  const grouped = format.kind === 'currency';
  const places = format.decimals ?? (format.kind === 'number' || grouped ? 2 : 0),
    decimal = places ? '.' + '0'.repeat(places) : '';
  return `${prefix}${grouped ? '#,##' : ''}0${decimal}${numberSuffix(format)}`;
}

type Color = (value: Parameters<typeof excelColor>[0]) => string | undefined;

function importFont(values: CellStyleProperties, font: Partial<ExcelJS.Font>, color: Color) {
  if (font.bold) values['font-weight'] = 'bold';
  if (font.italic) values['font-style'] = 'italic';
  const decorations = [
    font.underline && font.underline !== 'none' && 'underline',
    font.strike && 'line-through',
  ].filter(Boolean);
  if (decorations.length) values['text-decoration'] = decorations.join(' ');
  if (font.name && font.name !== 'Calibri') values['font-family'] = font.name;
  if (font.size && font.size !== 11) values['font-size'] = `${(font.size * 4) / 3}px`;
  const foreground = color(font.color);
  if (foreground) values.color = foreground;
}

function importAlignment(values: CellStyleProperties, alignment: Partial<ExcelJS.Alignment>) {
  if (alignment.horizontal) values['text-align'] = alignment.horizontal;
  if (alignment.vertical) values['vertical-align'] = alignment.vertical;
  if (alignment.wrapText) values['white-space'] = 'pre-wrap';
  if (alignment.indent) values['text-indent'] = `${alignment.indent}em`;
}

/** Map an Excel cell style to the model's style properties; the caller serializes them. */
export function importCellStyle(
  style: Partial<ExcelJS.Style>,
  colors: WorkbookColors,
): CellStyleProperties {
  const color: Color = (value) => excelColor(value, colors);
  const values: CellStyleProperties = {};
  importFont(values, style.font ?? {}, color);
  const fill = style.fill;
  if (fill?.type === 'pattern' && fill.pattern === 'solid') {
    const background = color(fill.fgColor);
    if (background) values['background-color'] = background;
  }
  importAlignment(values, style.alignment ?? {});
  for (const side of SIDES) {
    const border = style.border?.[side];
    if (border?.style)
      values[`border-${side}`] =
        `${borderStroke(border.style) ?? '1px solid'} ${color(border.color) ?? '#000000'}`;
  }
  return values;
}

function exportFont(properties: CellStyleProperties): Partial<ExcelJS.Font> {
  const font: Partial<ExcelJS.Font> = {};
  if (properties['font-weight'] === 'bold') font.bold = true;
  if (properties['font-style'] === 'italic') font.italic = true;
  const decorations = properties['text-decoration']?.split(/\s+/);
  if (decorations?.includes('line-through')) font.strike = true;
  if (decorations?.includes('underline')) font.underline = true;
  if (properties['font-family']) font.name = properties['font-family'];
  if (properties['font-size']) font.size = (Number.parseFloat(properties['font-size']) * 3) / 4;
  if (properties.color) font.color = argb(properties.color);
  return font;
}

function exportAlignment(properties: CellStyleProperties): Partial<ExcelJS.Alignment> {
  const alignment: Partial<ExcelJS.Alignment> = {
    horizontal: (properties['text-align'] ?? 'center') as ExcelJS.Alignment['horizontal'],
  };
  if (properties['vertical-align'])
    alignment.vertical = properties['vertical-align'] as ExcelJS.Alignment['vertical'];
  if (properties['white-space'] === 'pre-wrap') alignment.wrapText = true;
  const indent = /^(\d+)em$/.exec(properties['text-indent'] ?? '');
  if (indent) alignment.indent = Number(indent[1]);
  return alignment;
}

export function exportCellStyle(properties: CellStyleProperties): Partial<ExcelJS.Style> {
  const background = properties['background-color'];
  const style: Partial<ExcelJS.Style> = {
    font: exportFont(properties),
    alignment: exportAlignment(properties),
    border: exportBorders(properties),
  };
  if (background) style.fill = { type: 'pattern', pattern: 'solid', fgColor: argb(background) };
  return style;
}
