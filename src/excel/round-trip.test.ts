import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { createWorkbook } from '../model/workbook.js';
import { convertXlsx } from './convert.js';
import { exportXlsxWithReport } from './write.js';

describe('SE-XLSX-1.1: authored cell kinds and sparse geometry', () => {
  it('keeps exact numeric XML after a self-closing styled blank and imports blank row geometry', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Details');
    sheet.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
    sheet.getCell('B1').value = 0;
    sheet.getRow(5).height = 30;
    sheet.getRow(5).hidden = true;
    const files = unzipSync(new Uint8Array(await workbook.xlsx.writeBuffer()));
    const path = 'xl/worksheets/sheet1.xml';
    const xml = strFromU8(files[path]);
    expect(xml).toContain('<c r="A1" s="1"/>');
    const decimal = '0.9999999999999999999999999';
    files[path] = strToU8(xml.replace('<v>0</v>', `<v>${decimal}</v>`));

    const converted = await convertXlsx(zipSync(files));
    const actual = converted.workbook.worksheets[0];
    expect(actual.data).toEqual([[null, decimal]]);
    expect(actual.style?.A1).toContain('background-color: #ff0000');
    expect(actual.cellProvenance?.A1).toBeUndefined();
    expect(actual.rows?.['4']).toEqual({ height: 40 });
    expect(converted.report.warnings).toContainEqual(
      expect.objectContaining({ code: 'hidden-row' }),
    );
  });

  it('retains text that resembles an authored number, a formula, an apostrophe escape or a quantity', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Types');
    sheet.getRow(1).values = ['00123', '=1+1', "'as written", '3 kg'];
    sheet.getCell('D1').numFmt = '0.00 "kg"';
    sheet.getCell('E1').value = { error: '#DIV/0!' };
    sheet.getCell('F1').value = { formula: '1+1', result: 99 };

    const imported = await convertXlsx(new Uint8Array(await workbook.xlsx.writeBuffer()));
    const output = calculateWorkbook(imported.workbook);
    expect(output.worksheets[0].values[0].slice(0, 5)).toEqual([
      '00123',
      '=1+1',
      "'as written",
      '3 kg',
      '#DIV/0!',
    ]);
    expect(output.worksheets[0].values[0][5]).toMatchObject({ numerator: '2', denominator: '1' });
    expect(imported.report.formulas).toBe(1);
    expect(imported.report.warnings).toContainEqual(
      expect.objectContaining({ code: 'static-error' }),
    );

    const exported = await exportXlsxWithReport(imported.workbook, output);
    const opened = new ExcelJS.Workbook();
    await opened.xlsx.load(exported.bytes as never);
    expect(opened.worksheets[0].getCell('A1').value).toBe('00123');
    expect(opened.worksheets[0].getCell('B1').value).toBe('=1+1');
    expect(opened.worksheets[0].getCell('D1').value).toBe('3 kg');
    expect(opened.worksheets[0].getCell('F1').formula).toBe('1+1');
  });

  it('identifies the location when XLSX text exceeds the workbook text limit', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Details').getCell('B2').value = 'x'.repeat(10_001);
    const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
    await expect(convertXlsx(bytes)).rejects.toThrow(
      'Details!B2: cell exceeds the workbook text limit',
    );
  });
});

describe('SE-XLSX-4.1: number masks and sparse formatting', () => {
  it('separates masks from quoted text and reports unsupported modifiers and elapsed time', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.properties.date1904 = true;
    const sheet = workbook.addWorksheet('Formats');
    const masks = ['[Red]0.00', '0.0 "days"', '[h]:mm', 'mm', 'hh:mm:ss'];
    masks.forEach((mask, x) => {
      const cell = sheet.getCell(1, x + 1);
      cell.value = 0.5;
      cell.numFmt = mask;
    });

    const imported = await convertXlsx(new Uint8Array(await workbook.xlsx.writeBuffer()));
    const actual = imported.workbook.worksheets[0];
    expect(actual.data[0]).toEqual(['0.5', '0.5', '0.5', '1462.5', '0.5']);
    expect(actual.formats).toEqual({
      A1: { kind: 'number', decimals: 2 },
      B1: { kind: 'number', decimals: 1 },
      D1: { kind: 'date' },
      E1: { kind: 'time' },
    });
    const warningCodes = imported.report.warnings.map(({ code }) => code);
    expect(warningCodes).toEqual(
      expect.arrayContaining(masks.slice(0, 3).map((mask) => `number-format:${mask}`)),
    );
  });

  it('exports a style and number format outside the authored data matrix', async () => {
    const workbook = createWorkbook([['base']]);
    const sheet = workbook.worksheets[0];
    sheet.style = { B5: 'background-color: #ff0000' };
    sheet.formats = { B5: { kind: 'currency', currency: 'EUR' } };
    const exported = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
    const opened = new ExcelJS.Workbook();
    await opened.xlsx.load(exported.bytes as never);
    const blank = opened.worksheets[0].getCell('B5');
    expect(blank.value).toBeNull();
    expect(blank.fill).toMatchObject({ fgColor: { argb: 'FFff0000' } });
    expect(blank.numFmt).toContain('[$EUR-409]');
    const imported = await convertXlsx(exported.bytes);
    expect(imported.workbook.worksheets[0].data).toEqual([['base']]);
    expect(imported.workbook.worksheets[0].style?.B5).toContain('background-color: #ff0000');
  });
});

it('SE-XLSX-1.1: removing hyperlinks retains exact numbers and formulas even with stale caches', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Links');
  sheet.getCell('A1').value = { formula: '1+1', result: 99 };
  sheet.getCell('B1').value = 2;
  sheet.getCell('C1').value = { text: 'Label', hyperlink: 'https://example.org' };
  sheet.getCell('D1').value = '';
  const parts = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(
    strFromU8(parts[path])
      .replace('<v>2</v>', '<v>2.0000000000000001</v>')
      .replace(
        '<hyperlinks>',
        '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" location="Links!D1"/>',
      ),
  );
  const { workbook, report } = await convertXlsx(zipSync(parts));
  expect(workbook.worksheets[0].data[0]).toEqual(['=1+1', '2.0000000000000001', 'Label', "'"]);
  const result = calculateWorkbook(workbook);
  expect(result.worksheets[0].values[0][0]).toMatchObject({ numerator: '2' });
  expect(result.worksheets[0].values[0][3]).toBe('');
  expect(report.formulas).toBe(1);
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'hyperlink',
      count: 3,
      locations: ['Links!A1', 'Links!B1', 'Links!C1'],
    }),
  );
});

it('SE-XLSX-1.1: reports discarded workbook names used by retained formulas', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Pricing');
  sheet.getCell('A1').value = 0.2;
  sheet.getCell('A1').name = 'Rate';
  sheet.getCell('B1').value = { formula: '100*Rate', result: 20 };
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0][1]).toBe('=100*Rate');
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'defined-name',
      disposition: 'not-imported',
      locations: ['Rate'],
    }),
  );
});

it('SE-XLSX-1.1, SE-XLSX-2.1: retains indentation, combined decorations and representable borders', async () => {
  const book = new ExcelJS.Workbook();
  const cell = book.addWorksheet('Layout').getCell('B2');
  cell.value = 'Label';
  cell.font = { strike: true, underline: true };
  cell.alignment = { horizontal: 'left', indent: 2 };
  cell.border = {
    bottom: { style: 'double', color: { argb: 'FF123456' } },
    top: { style: 'mediumDashed' },
    right: { style: 'dashDot' },
  };
  const imported = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(imported.report.warnings).toContainEqual(
    expect.objectContaining({ code: 'border-style', locations: ['Layout!B2'] }),
  );
  const output = await exportXlsxWithReport(
    imported.workbook,
    calculateWorkbook(imported.workbook),
  );
  const opened = new ExcelJS.Workbook();
  await opened.xlsx.load(output.bytes as never);
  const restored = opened.worksheets[0].getCell('B2');
  expect(restored.font).toMatchObject({ strike: true, underline: true });
  expect(restored.alignment.indent).toBe(2);
  expect(restored.border).toMatchObject({
    bottom: { style: 'double', color: { argb: 'FF123456' } },
    top: { style: 'mediumDashed' },
    right: { style: 'thin' },
  });
});

it('SE-XLSX-1.1: keeps explicitly empty inline text distinct from an unwritten cell', async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Text').getCell('D1').value = 'end';
  const parts = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      '<c r="D1"',
      '<c r="A1" t="inlineStr"><is><t/></is></c><c r="B1" t="str"><v/></c><c r="D1"',
    ),
  );
  const { workbook } = await convertXlsx(zipSync(parts));
  const result = calculateWorkbook(workbook);
  expect(result.worksheets[0].values[0]).toEqual(['', '', null, 'end']);
  const output = await exportXlsxWithReport(workbook, result);
  const opened = new ExcelJS.Workbook();
  await opened.xlsx.load(output.bytes as never);
  expect(['A1', 'B1', 'C1'].map((address) => opened.worksheets[0].getCell(address).value)).toEqual([
    '',
    '',
    null,
  ]);
});

it('SE-XLSX-1.1: repeated number masks yield independently editable cell formats and separate losses', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Amounts');
  for (const address of ['A1', 'B1']) {
    sheet.getCell(address).value = 1;
    sheet.getCell(address).numFmt = '[Red]0.00';
  }
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  const formats = workbook.worksheets[0].formats ?? {};
  formats.A1.decimals = 4;
  expect(formats.B1.decimals).toBe(2);
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'number-format:[Red]0.00',
      count: 2,
      locations: ['Amounts!A1', 'Amounts!B1'],
    }),
  );
});

it.each([false, true])(
  'SE-XLSX-1.1, SE-XLSX-4.1: keeps ISO-typed date spelling as text and reports only authored dates (date1904=%s)',
  async (date1904) => {
    const book = new ExcelJS.Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet('Times');
    const dates = [
      '2024-02-29',
      '2024-02-29T23:59:58.123456789-05:30',
      '2024-03-01T05:29:58.123456789Z',
    ];
    for (const address of ['A1', 'B1', 'C1', 'D1']) {
      sheet.getCell(address).value = 1;
      sheet.getCell(address).numFmt = 'yyyy-mm-dd hh:mm:ss';
    }
    sheet.getCell('C1').numFmt = '0.00 "kg"';
    sheet.getCell('E1').value = { formula: '1+1', result: 99 };
    sheet.getCell('A2').value = { formula: 'ISTEXT(B1)' };
    sheet.getCell('B2').value = { formula: 'COUNT(A1:D1)' };

    const parts = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
    const path = 'xl/worksheets/sheet1.xml';
    const xml = strFromU8(parts[path])
      .replaceAll(
        /(<c r="([ABC])1"[^>]*)><v>1<\/v>/g,
        (_, start: string, column: string) =>
          `${start} t="d"><v>${dates[column.charCodeAt(0) - 65]}</v>`,
      )
      .replace(/(<c r="E1"[^>]*)>(<f>1\+1<\/f>)<v>99<\/v>/, `$1 t="d">$2<v>${dates[0]}</v>`);
    parts[path] = strToU8(xml);
    const { workbook, report } = await convertXlsx(zipSync(parts));
    expect(workbook.worksheets[0].data[0]).toEqual([...dates, date1904 ? '1463' : '1', '=1+1']);
    expect(workbook.worksheets[0].formats).toEqual({ D1: { kind: 'datetime' } });
    expect(report.warnings).toContainEqual(
      expect.objectContaining({
        code: 'iso-date-text',
        disposition: 'stored-value',
        count: 3,
        locations: ['Times!A1', 'Times!B1', 'Times!C1'],
      }),
    );
    const result = calculateWorkbook(workbook);
    expect(result.worksheets[0].values[0].slice(0, 3)).toEqual(dates);
    expect(result.worksheets[0].values[0][4]).toMatchObject({ numerator: '2' });
    expect(result.worksheets[0].values[1]).toEqual([
      true,
      expect.objectContaining({ numerator: '1' }),
    ]);

    const exported = await exportXlsxWithReport(workbook, result);
    const opened = new ExcelJS.Workbook();
    await opened.xlsx.load(exported.bytes as never);
    expect(
      ['A1', 'B1', 'C1'].map((address) => opened.worksheets[0].getCell(address).value),
    ).toEqual(dates);
    const reopened = await convertXlsx(exported.bytes);
    expect(reopened.workbook.worksheets[0].data[0]).toEqual(workbook.worksheets[0].data[0]);
    expect(reopened.report.warnings.some(({ code }) => code === 'iso-date-text')).toBe(false);
  },
);
