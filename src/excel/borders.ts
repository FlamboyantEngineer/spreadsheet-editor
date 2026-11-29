import type ExcelJS from 'exceljs';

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

const styles = new Map<string, ExcelJS.BorderStyle>(
  Object.entries(STROKES).map(([name, css]) => [css, name as ExcelJS.BorderStyle]),
);

export function borderStroke(style: ExcelJS.BorderStyle): string | undefined {
  return Object.hasOwn(STROKES, style) ? STROKES[style as keyof typeof STROKES] : undefined;
}

export function excelBorder(value: string): Partial<ExcelJS.Border> {
  const color = /#[a-f0-9]{6}/i.exec(value)?.[0] ?? '#000000';
  const stroke = value.replace(color, '').trim();
  return { style: styles.get(stroke) ?? 'thin', color: { argb: 'FF' + color.slice(1) } };
}
