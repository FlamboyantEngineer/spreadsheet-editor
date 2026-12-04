import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { createWorkbook } from '../model/workbook.js';
import { convertXlsx } from './convert.js';
import { loadXlsx } from './load-xlsx.js';
import { exportXlsxWithReport } from './write.js';

it('SE-XLSX-1.1, SE-XLSX-2.1: preserves independent edge formatting inside a merge', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Borders');
  sheet.getCell('A1').value = 'header';
  sheet.mergeCellsWithoutStyle('A1:C2');
  sheet.getCell('A1').border = { left: { style: 'thin' } };
  sheet.getCell('C2').border = { bottom: { style: 'double' }, right: { style: 'thick' } };
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  const model = workbook.worksheets[0];
  expect(model.data).toEqual([['header']]);
  expect(report.cells).toBe(1);
  expect(model.style?.C2).toContain('border-right: 3px solid');
  const output = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const restored = new ExcelJS.Workbook();
  await loadXlsx(restored, output.bytes);
  expect(restored.worksheets[0].getCell('C2').border).toMatchObject({
    bottom: { style: 'double' },
    right: { style: 'thick' },
  });
});

it('SE-XLSX-2.1: reports underlying authored cells that Excel cannot retain in a merged range', async () => {
  const workbook = createWorkbook([
    ['header', '=1+2', null],
    [false, null, "'"],
  ]);
  workbook.worksheets[0].mergeCells = { A1: [3, 2] };
  const { report } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'merged-cell-content',
      disposition: 'not-exported',
      count: 3,
      locations: ['Sheet1!B1', 'Sheet1!A2', 'Sheet1!C2'],
    }),
  );
});

it('SE-XLSX-4.1: normalizes 1904 dates with fractional-second masks and retains time-only serials', async () => {
  const book = new ExcelJS.Workbook();
  book.properties.date1904 = true;
  const sheet = book.addWorksheet('Log');
  for (const [address, mask] of [
    ['A1', 'yyyy-mm-dd hh:mm:ss.000'],
    ['B1', 'mm:ss.0'],
    ['C1', '0.000'],
  ]) {
    sheet.getCell(address).value = 0.125;
    sheet.getCell(address).numFmt = mask;
  }
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0]).toEqual(['1462.125', '0.125', '0.125']);
  expect(workbook.worksheets[0].formats).toMatchObject({
    A1: { kind: 'datetime' },
    B1: { kind: 'time' },
    C1: { kind: 'number', decimals: 3 },
  });
  expect(
    report.warnings
      .filter((warning) => warning.code.startsWith('number-format:'))
      .flatMap((warning) => warning.locations),
  ).toEqual(['Log!A1', 'Log!B1']);
});

it('SE-XLSX-2.1: writes legacy powers as Excel formulas with the authored grouping', async () => {
  const formulas = [
    '=2**3**2',
    '=2^3^2',
    '=2**3^2',
    '=2^3**2',
    '=SUM(2**3,4**2)',
    '=IF(TRUE,"x**y",2**4)',
    '=2**(3+1)*2',
    '=2**MAX(2,3)**2',
  ];
  const workbook = createWorkbook([formulas]);
  const result = calculateWorkbook(workbook);
  const { bytes, report } = await exportXlsxWithReport(workbook, result);
  const book = new ExcelJS.Workbook();
  await loadXlsx(book, bytes);
  expect(formulas.map((_, x) => book.worksheets[0].getCell(1, x + 1).formula)).toEqual([
    '2^(3^(2))',
    '2^3^2',
    '2^(3^2)',
    '2^3^(2)',
    'SUM(2^(3),4^(2))',
    'IF(TRUE,"x**y",2^(4))',
    '2^((3+1))*2',
    '2^(MAX(2,3)^(2))',
  ]);
  expect(report.warnings).toEqual([]);
  const restored = await convertXlsx(bytes);
  expect(calculateWorkbook(restored.workbook).worksheets[0].values).toEqual(
    result.worksheets[0].values,
  );
});

it('SE-XLSX-2.1: quotes multiword worksheet references using the name actually exported', async () => {
  const workbook = createWorkbook([
    ['=Sales  Data!A1+1', "='Sales   Data'!A1", "='Sales Data!A1'"],
  ]);
  workbook.worksheets.push({ id: 'sales', name: 'Sales Data', data: [['4']] });
  const calc = calculateWorkbook(workbook);
  const { bytes } = await exportXlsxWithReport(workbook, calc);
  const book = new ExcelJS.Workbook();
  await loadXlsx(book, bytes);
  expect(['A1', 'B1', 'C1'].map((a) => book.worksheets[0].getCell(a).formula)).toEqual([
    "'Sales Data'!A1+1",
    "'Sales Data'!A1",
    '"Sales Data!A1"',
  ]);
  const { workbook: imported } = await convertXlsx(bytes);
  expect(calculateWorkbook(imported).worksheets[0].values).toEqual(calc.worksheets[0].values);
});

it('SE-XLSX-4.1: retains a recognized locale on a General format for authored and blank cells', async () => {
  const workbook = createWorkbook([['label']]);
  workbook.worksheets[0].formats = {
    A1: { kind: 'general', locale: 'de-DE' },
    C2: { kind: 'general', locale: 'de-DE' },
  };
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const restored = await convertXlsx(bytes);
  expect(restored.workbook.worksheets[0].formats).toEqual(workbook.worksheets[0].formats);
});

it('SE-XLSX-1.1: applies a workbook’s indexed palette and theme names independently of XML prefix', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Palette');
  sheet.getCell('A1').value = 'indexed';
  // ExcelJS writes `indexed` and `tint` colors; its typings name only `argb` and `theme`.
  const indexed: Partial<ExcelJS.Color> & { indexed: number } = { indexed: 0 };
  sheet.getCell('A1').font = { color: indexed };
  sheet.getCell('B1').value = 'theme';
  sheet.getCell('B1').font = { color: { theme: 4 } };
  const files = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const theme = 'xl/theme/theme1.xml',
    styles = 'xl/styles.xml';
  files[theme] = strToU8(
    strFromU8(files[theme]).replaceAll('a:', 'draw:').replace('xmlns:a=', 'xmlns:draw='),
  );
  files[styles] = strToU8(
    strFromU8(files[styles]).replace(
      '</styleSheet>',
      '<colors><indexedColors><rgbColor rgb="FF359CAF"/></indexedColors></colors></styleSheet>',
    ),
  );
  const { workbook } = await convertXlsx(zipSync(files));
  expect(workbook.worksheets[0].style?.A1).toContain('color: #359caf');
  expect(workbook.worksheets[0].style?.B1).toContain('color: #4f81bd');
});

it('SE-XLSX-1.1: aligns literal Excel text by its stored type even when it spells an error', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Labels');
  sheet.addRow(['#tag', '#DIV/0!', { error: '#DIV/0!' }, false, 7, '#left']);
  sheet.getCell('F1').alignment = { horizontal: 'right' };
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].style).toEqual({
    A1: 'text-align: left',
    B1: 'text-align: left',
    C1: 'text-align: center',
    D1: 'text-align: center',
    E1: 'text-align: right',
    F1: expect.stringContaining('text-align: right'),
  });
  expect(report.warnings.find((warning) => warning.code === 'static-error')?.locations).toEqual([
    'Labels!C1',
  ]);
});
