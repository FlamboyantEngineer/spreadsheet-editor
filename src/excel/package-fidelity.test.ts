import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { createWorkbook } from '../model/workbook.js';
import { convertXlsx } from './convert.js';
import { loadXlsx } from './load-xlsx.js';
import { exportXlsxWithReport } from './write.js';

it('SE-XLSX-1.1: phonetic guides retain the base text, following formulas, and row geometry', async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet('Readings');
  sheet.addRow(['first', { formula: '1+2', result: 999 }, true]);
  sheet.getCell('B1').font = { bold: true };
  sheet.getRow(1).height = 30;
  const parts = unzipSync(new Uint8Array(await source.xlsx.writeBuffer()));
  const key = 'xl/worksheets/sheet1.xml';
  const reading = '<rPh sb="0" eb="3"><t>にほんご</t></rPh>';
  const xml = strFromU8(parts[key]).replace(
    /<c r="A1"[^>]*>[\s\S]*?<\/c>/,
    '<c r="A1" t="inlineStr"><is><t>日本語</t>' + reading + '<phoneticPr fontId="0"/></is></c>',
  );
  parts[key] = strToU8(xml);
  const { workbook, report } = await convertXlsx(zipSync(parts));
  const result = workbook.worksheets[0];
  expect(result.data[0]).toEqual(['日本語', '=1+2', true]);
  expect(result.style?.B1).toContain('font-weight: bold');
  expect(result.rows?.['0'].height).toBe(40);
  expect(report.warnings).toContainEqual(
    expect.objectContaining({ code: 'phonetic-text', count: 1, locations: ['Readings!A1'] }),
  );
});

it('SE-XLSX-2.1: control characters in formula source and captured text survive XML parsing', async () => {
  const value = 'line\r\n<end>&\u007f';
  const workbook = createWorkbook([
    [null, '="' + value + '"', '=A2', '=B2'],
    ["'" + value, 'ordinary'],
  ]);
  workbook.worksheets[0].style = { A1: 'font-weight: bold' };
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const sheet = (await loadXlsx(new ExcelJS.Workbook(), bytes)).worksheets[0];
  expect(sheet.getCell('B1').formula).toBe('"' + value + '"');
  expect(sheet.getCell('B1').result).toBe(value);
  expect(sheet.getCell('C1').result).toBe(value);
  expect(sheet.getCell('D1').result).toBe('ordinary');
  expect((await convertXlsx(bytes)).workbook.worksheets[0].data[0][1]).toBe('="' + value + '"');
});

it('SE-XLSX-1.1: resolves workbook-relative targets and relationship namespace aliases for reordered tabs', async () => {
  const source = new ExcelJS.Workbook();
  source.addWorksheet('North').addRow(['first', { formula: 'South!A1', result: 100 }]);
  source.addWorksheet('South').addRow([2.5, true]);
  const parts = unzipSync(new Uint8Array(await source.xlsx.writeBuffer()));
  const wb = 'xl/workbook.xml',
    rels = 'xl/_rels/workbook.xml.rels';
  let xml = strFromU8(parts[wb]).replace(
    /(<sheet [^>]*name="North"[^>]*\/>)(<sheet [^>]*name="South"[^>]*\/>)/,
    '$2$1',
  );
  xml = xml.replace('xmlns:r=', 'xmlns:rel=').replaceAll('r:id=', 'rel:id=');
  parts[wb] = strToU8(xml);
  parts[rels] = strToU8(
    strFromU8(parts[rels]).replace(
      /Target="worksheets\/sheet1.xml"/,
      'Target="./worksheets/sheet1.xml"',
    ),
  );
  const { workbook, report } = await convertXlsx(zipSync(parts));
  expect(workbook.worksheets.map((s) => s.name)).toEqual(['South', 'North']);
  expect(workbook.worksheets.map((s) => s.data[0])).toEqual([
    ['2.5', true],
    ['first', '=South!A1'],
  ]);
  expect(report.worksheets).toBe(2);
  expect(calculateWorkbook(workbook).worksheets[1].values[0][1]).toMatchObject({
    numerator: '5',
    denominator: '2',
  });
});

it('SE-CHROME-1.1, SE-XLSX-2.1: repeated shorthand and permuted stroke tokens keep CSS border precedence', async () => {
  const workbook = createWorkbook([['before', 'after']]);
  workbook.worksheets[0].style = {
    A1: 'border: 1px solid #000; border-top: 3px double #f00; border: #369 DASHED 2px',
    B1: 'border-top: 3px double #000; border: 1px solid #444; border-top: double 3px #090; border-right: .0px solid #000; border-left: -0px solid #fff',
  };
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const sheet = (await loadXlsx(new ExcelJS.Workbook(), bytes)).worksheets[0];
  for (const edge of ['top', 'right', 'bottom', 'left'] as const)
    expect(sheet.getCell('A1').border[edge]).toMatchObject({
      style: 'mediumDashed',
      color: { argb: expect.stringMatching(/^ff336699$/i) },
    });
  expect(sheet.getCell('B1').border.right?.style).toBeUndefined();
  expect(sheet.getCell('B1').border.left?.style).toBeUndefined();
  expect(sheet.getCell('B1').border.top).toMatchObject({
    style: 'double',
    color: { argb: expect.stringMatching(/^ff009900$/i) },
  });
});

it('SE-XLSX-1.1: identifies each cell that uses a phonetic shared string and leaves other strings alone', async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Shared').addRow(['日本語', 'other', '日本語']);
  const files = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const path = 'xl/sharedStrings.xml';
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      '</t></si>',
      '</t><rPh sb="0" eb="3"><t>にほんご</t></rPh><phoneticPr fontId="0"/></si>',
    ),
  );
  const { workbook, report } = await convertXlsx(zipSync(files));
  expect(workbook.worksheets[0].data[0]).toEqual(['日本語', 'other', '日本語']);
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'phonetic-text',
      count: 2,
      locations: ['Shared!A1', 'Shared!C1'],
    }),
  );
});

it('SE-XLSX-2.1: reuses adjacent styles while preserving changes to either the CSS or number mask', async () => {
  const workbook = createWorkbook([[1, 2, 3, 4, 5]]);
  const sheet = workbook.worksheets[0];
  sheet.style = {
    A1: 'font-weight: bold',
    B1: 'font-weight: bold',
    C1: 'font-weight: bold',
    D1: 'font-style: italic',
    E1: 'font-weight: bold',
  };
  sheet.formats = {
    A1: { kind: 'number', decimals: 2 },
    B1: { kind: 'number', decimals: 2 },
    C1: { kind: 'percent' },
    D1: { kind: 'percent' },
    E1: { kind: 'number', decimals: 2 },
  };
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const reopened = (await loadXlsx(new ExcelJS.Workbook(), bytes)).worksheets[0];
  expect(
    [1, 2, 3, 4, 5].map((col) => {
      const cell = reopened.getCell(1, col);
      return [cell.value, cell.numFmt, Boolean(cell.font.bold), Boolean(cell.font.italic)];
    }),
  ).toEqual([
    [1, '0.00', true, false],
    [2, '0.00', true, false],
    [3, '0%', true, false],
    [4, '0%', false, true],
    [5, '0.00', true, false],
  ]);
});
