import type ExcelJS from 'exceljs';
import type { CellStyleProperties } from '../model/cell-styles.js';

const EXCEL_HORIZONTAL: readonly NonNullable<ExcelJS.Alignment['horizontal']>[] = [
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
];
const EXCEL_VERTICAL: readonly NonNullable<ExcelJS.Alignment['vertical']>[] = [
  'top',
  'middle',
  'bottom',
  'distributed',
  'justify',
];

function excelHorizontal(value: string | undefined): ExcelJS.Alignment['horizontal'] {
  return EXCEL_HORIZONTAL.find((known) => known === value) ?? 'center';
}

function excelVertical(value: string | undefined): ExcelJS.Alignment['vertical'] | undefined {
  return EXCEL_VERTICAL.find((known) => known === value);
}

export function exportAlignment(properties: CellStyleProperties): Partial<ExcelJS.Alignment> {
  const alignment: Partial<ExcelJS.Alignment> = {
    horizontal: excelHorizontal(properties['text-align']),
  };
  const vertical = excelVertical(properties['vertical-align']);
  if (vertical) alignment.vertical = vertical;
  if (properties['white-space'] === 'pre-wrap') alignment.wrapText = true;
  const indent = /^(\d+)em$/.exec(properties['text-indent'] ?? '');
  if (indent) alignment.indent = Number(indent[1]);
  return alignment;
}
