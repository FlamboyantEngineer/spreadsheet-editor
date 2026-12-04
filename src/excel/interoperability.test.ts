import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { createWorkbook } from '../model/workbook.js';
import { convertXlsx } from './convert.js';
import { loadXlsx } from './load-xlsx.js';
import { exportXlsxWithReport } from './write.js';

it('SE-XLSX-1.1: shared formulas move relative references and keep quoted text and sheet names', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Main');
  book.addWorksheet('Q1').getCell('D5').value = 'z';
  sheet.getCell('A1').value = 'one';
  sheet.getCell('A2').value = 'two';
  sheet.fillFormula('B1:B2', 'A1&"A1"&\'Q1\'!$D$5', () => 'wrong');
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[1][1]).toBe('=A2&"A1"&\'Q1\'!$D$5');
  expect(calculateWorkbook(workbook).worksheets[0].values[1][1]).toBe('twoA1z');
  expect(report.formulas).toBe(2);
});

it('SE-XLSX-1.1, SE-XLSX-2.1: maps Excel future-function names without rewriting quoted text or unknown calls', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Pricing');
  const formula = '_xlfn.IFS(_xlfn.CEILING.MATH(1.2)=2,"_xlfn.IFS(",TRUE,"other")';
  sheet.getCell('A1').value = { formula, result: 'stale' };
  sheet.getCell('B1').value = { formula: '_xlfn.UNLISTED(1)' };
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0]).toEqual([
    '=IFS(CEILING.MATH(1.2)=2,"_xlfn.IFS(",TRUE,"other")',
    '=_xlfn.UNLISTED(1)',
  ]);
  expect(report.warnings.filter(({ code }) => code.startsWith('formula:'))).toEqual([
    expect.objectContaining({ code: 'formula:_XLFN.UNLISTED', count: 1 }),
  ]);
  const result = calculateWorkbook(workbook);
  expect(result.worksheets[0].values[0][0]).toBe('_xlfn.IFS(');
  const exported = await exportXlsxWithReport(workbook, result);
  const reopened = new ExcelJS.Workbook();
  await loadXlsx(reopened, exported.bytes);
  expect(reopened.worksheets[0].getCell('A1').formula).toBe(formula);
});

it('SE-XLSX-2.1: retains literal escape spellings, carriage returns and DEL in shared strings', async () => {
  const inputs = ['_x0041_', '_x005F_', '_x0041_x0042_', 'first\r\nsecond\rthird', 'a\u007fb'];
  const workbook = createWorkbook([inputs]);
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const xml = strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']);
  expect(xml).toContain('_x005F_x0041_');
  expect(xml).toContain('_x000D_');
  const reopened = await convertXlsx(bytes);
  expect(reopened.workbook.worksheets[0].data[0]).toEqual(inputs);
});

it('SE-XLSX-1.1: decodes XML entities and Excel escapes exactly once in inline and scalar text', async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Strings').getCell('A1').value = 'placeholder';
  const parts = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const path = 'xl/worksheets/sheet1.xml';
  const spelling = '&amp;amp; _x005F_x0041_ First_x000D_\nSecond';
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      /<c r="A1".*?<\/c>/,
      `<c r="A1" t="inlineStr"><is><t>${spelling}</t></is></c><c r="B1" t="str"><v>${spelling}</v></c>`,
    ),
  );
  const { workbook } = await convertXlsx(zipSync(parts));
  const expected = '&amp; _x0041_ First\r\nSecond';
  expect(workbook.worksheets[0].data[0]).toEqual([expected, expected]);
});

it('SE-XLSX-4.1: takes currency and locale from the default number-mask section only', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Masks');
  const masks = [
    '0.00;[$EUR-407]0.00',
    '0.00 "[$USD-409]"',
    '[$CHF]#,##0.00',
    '[$EUR-407]#,##0.00',
  ];
  masks.forEach((mask, x) => {
    const cell = sheet.getCell(1, x + 1);
    cell.value = 5;
    cell.numFmt = mask;
  });
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].formats).toEqual({
    A1: { kind: 'number', decimals: 2 },
    B1: { kind: 'number', decimals: 2 },
    C1: { kind: 'currency', currency: 'CHF', decimals: 2 },
    D1: { kind: 'currency', currency: 'EUR', locale: 'de-DE', decimals: 2 },
  });
  expect(
    report.warnings.filter(({ code }) => code.startsWith('number-format:')).map(({ code }) => code),
  ).toEqual(masks.slice(0, 2).map((mask) => 'number-format:' + mask));
});

it('SE-XLSX-1.1: reports a multi-cell array whose other stored cells become independent values', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Array');
  sheet.getCell('A1').value = 2;
  sheet.getCell('A2').value = 3;
  sheet.getCell('B1').value = { formula: 'TRANSPOSE(A1:A2)', result: 10 };
  sheet.getCell('C1').value = 99;
  const parts = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      '<f>TRANSPOSE(A1:A2)</f>',
      '<f t="array" ref="B1:C1">TRANSPOSE(A1:A2)</f>',
    ),
  );
  const { workbook, report } = await convertXlsx(zipSync(parts));
  expect(workbook.worksheets[0].data[0]).toEqual(['2', '=TRANSPOSE(A1:A2)', '99']);
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'array-formula-range',
      disposition: 'not-imported',
      count: 1,
      locations: ['Array!B1:C1'],
    }),
  );
});

it('SE-XLSX-2.1: exports editor string delimiters as Excel text and keeps quoted worksheet references', async () => {
  const workbook = createWorkbook([['label']]);
  workbook.worksheets[0].name = "Q'1";
  const formula = `='Q''1'!A1&' it''s "ready"'&" 'untouched'" `;
  workbook.worksheets[0].data[0].push(formula);
  const result = calculateWorkbook(workbook);
  const expected = `label it's "ready" 'untouched'`;
  expect(result.worksheets[0].values[0][1]).toBe(expected);
  const { bytes, report } = await exportXlsxWithReport(workbook, result);
  const opened = new ExcelJS.Workbook();
  await loadXlsx(opened, bytes);
  expect(opened.worksheets[0].getCell('B1').formula).toBe(
    `'Q''1'!A1&" it's ""ready"""&" 'untouched'" `,
  );
  expect(report.warnings).toEqual([]);
  const imported = await convertXlsx(bytes);
  expect(calculateWorkbook(imported.workbook).worksheets[0].values[0][1]).toBe(expected);
});

it('SE-XLSX-2.1: stores captured signed remainders while keeping postfix percent and quoted text as formulas', async () => {
  const workbook = createWorkbook([
    ['=7%3', '=-7%3', '=7%(-3)', '=50%', '="7%3"', '=SUM(7%3,50%)'],
  ]);
  const result = calculateWorkbook(workbook);
  const { bytes, report } = await exportXlsxWithReport(workbook, result);
  const reopened = new ExcelJS.Workbook();
  await loadXlsx(reopened, bytes);
  const sheet = reopened.worksheets[0];
  expect(['A1', 'B1', 'C1', 'F1'].map((address) => sheet.getCell(address).value)).toEqual([
    1, -1, 1, 1.5,
  ]);
  expect(sheet.getCell('D1').formula).toBe('50%');
  expect(sheet.getCell('D1').result).toBe(0.5);
  expect(sheet.getCell('E1').formula).toBe('"7%3"');
  expect(report.warnings).toEqual([
    expect.objectContaining({
      code: 'formula-remainder',
      disposition: 'stored-value',
      count: 4,
      locations: ['Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1', 'Sheet1!F1'],
    }),
  ]);
});

it('SE-XLSX-2.1: applies the stored-result policy to blank, unrepresentable and missing remainder results', async () => {
  const workbook = createWorkbook([['=7%3', '=7%3']]);
  const result = calculateWorkbook(workbook);
  result.worksheets[0].values[0] = [null, 'x'.repeat(32768)];
  const { bytes, report } = await exportXlsxWithReport(workbook, result);
  const reopened = new ExcelJS.Workbook();
  await loadXlsx(reopened, bytes);
  expect(reopened.worksheets[0].getCell('A1').value).toBeNull();
  expect(reopened.worksheets[0].getCell('B1').value).toBe('=7%3');
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'formula-stored-result',
      disposition: 'not-exported',
      locations: ['Sheet1!B1'],
    }),
  );
  expect(report.warnings.filter(({ code }) => code === 'formula-remainder')).toEqual([
    expect.objectContaining({ disposition: 'stored-value', count: 1, locations: ['Sheet1!A1'] }),
    expect.objectContaining({ disposition: 'not-exported', count: 1, locations: ['Sheet1!B1'] }),
  ]);
  result.worksheets[0].values[0].pop();
  await expect(exportXlsxWithReport(workbook, result)).rejects.toThrow(
    'Result does not match the row.',
  );
});

it('SE-XLSX-2.1: writes only the alignments Excel defines and leaves other CSS alignments out', async () => {
  const workbook = createWorkbook([['start', 'right', 'baseline']]);
  workbook.worksheets[0].style = {
    A1: 'text-align: start',
    B1: 'text-align: right; vertical-align: middle',
    C1: 'vertical-align: baseline',
  };
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const styles = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  expect(styles).not.toContain('"start"');
  expect(styles).not.toContain('"baseline"');
  const reopened = new ExcelJS.Workbook();
  await loadXlsx(reopened, bytes);
  const row = reopened.worksheets[0].getRow(1);
  expect(row.getCell(1).alignment).toEqual({ horizontal: 'center' });
  expect(row.getCell(2).alignment).toEqual({ horizontal: 'right', vertical: 'middle' });
  expect(row.getCell(3).alignment).toEqual({ horizontal: 'center' });
});
