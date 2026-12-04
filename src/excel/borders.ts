import type ExcelJS from 'exceljs';
import { argb } from './colors.js';

/** The Excel strokes the cell's CSS border can retain exactly. */
const STROKES = {
  thin: '1px solid',
  medium: '2px solid',
  thick: '3px solid',
  dotted: '1px dotted',
  dashed: '1px dashed',
  mediumDashed: '2px dashed',
  double: '3px double',
} satisfies Partial<Record<ExcelJS.BorderStyle, string>>;

export const SIDES = ['top', 'right', 'bottom', 'left'] as const;

function isStroke(name: string): name is keyof typeof STROKES {
  return Object.hasOwn(STROKES, name);
}

const styles = new Map<string, ExcelJS.BorderStyle>(
  Object.entries(STROKES).flatMap(([name, css]) => (isStroke(name) ? [[css, name] as const] : [])),
);

export function borderStroke(style: ExcelJS.BorderStyle): string | undefined {
  return isStroke(style) ? STROKES[style] : undefined;
}

function excelBorder(value: string, foreground?: string): Partial<ExcelJS.Border> {
  const token = /#(?:[a-f0-9]{6}|[a-f0-9]{3})\b|\bcurrentColor\b/i.exec(value)?.[0];
  const color = token?.startsWith('#') ? token : (foreground ?? '#000000');
  const parts = value
    .replace(token ?? '', '')
    .trim()
    .toLowerCase()
    .split(/\s+/);
  // Only a whole zero-width or hidden token removes the edge; fractional widths such as 0.5px remain.
  if (parts.some((part) => /^(?:none|hidden|[+-]?(?:0+(?:\.0+)?|\.0+)(?:[a-z]+)?)$/i.test(part)))
    return {};
  const stroke = styles.get(parts.join(' ')) ?? styles.get(parts.reverse().join(' '));
  return { style: stroke ?? 'thin', color: argb(color) };
}

/** A later border declaration can overwrite individual edges, and later edges override the shorthand. */
export function exportBorders(properties: Record<string, string>): Partial<ExcelJS.Borders> {
  const result: Partial<ExcelJS.Borders> = {};
  for (const [property, value] of Object.entries(properties)) {
    if (property === 'border') {
      const border = excelBorder(value, properties.color);
      for (const side of SIDES) result[side] = border;
    } else if (property.startsWith('border-')) {
      const side = SIDES.find((candidate) => property === 'border-' + candidate);
      if (side) result[side] = excelBorder(value, properties.color);
    }
  }
  return result;
}
