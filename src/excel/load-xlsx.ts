import { Readable } from 'node:stream';
import type ExcelJS from 'exceljs';

/**
 * Loads package bytes into an ExcelJS workbook. The stream reader concatenates the chunks and
 * loads them exactly as `xlsx.load` does, and its typings accept plain bytes.
 */
export function loadXlsx(
  book: ExcelJS.Workbook,
  bytes: Uint8Array,
  options?: Partial<ExcelJS.XlsxReadOptions>,
): Promise<ExcelJS.Workbook> {
  return book.xlsx.read(Readable.from([bytes]), options);
}
