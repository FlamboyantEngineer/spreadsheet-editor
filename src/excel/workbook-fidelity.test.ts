import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it, vi } from 'vitest';
import { calculateWorkbook } from '../calculation/evaluator.js';
import { createWorkbook } from '../model/workbook.js';
import { convertXlsx } from './convert.js';
import { loadXlsx } from './load-xlsx.js';
import { exportXlsx, importXlsx } from './process.js';
import { exportXlsxWithReport } from './write.js';

it('SE-XLSX-1.1: preserves the order and exact data of worksheets around a chart-only tab', async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('First').getCell('A1').value = 'first';
  book.addWorksheet('Chart');
  book.addWorksheet('Last').getCell('C2').value = 5.25;
  const files = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  const rels = 'xl/_rels/workbook.xml.rels';
  files[rels] = strToU8(
    strFromU8(files[rels]).replace(
      /worksheet" Target="worksheets\/sheet2/,
      'chartsheet" Target="chartsheets/sheet1',
    ),
  );
  delete files['xl/worksheets/sheet2.xml'];
  files['xl/chartsheets/sheet1.xml'] = strToU8(
    '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
  );
  files['[Content_Types].xml'] = strToU8(
    strFromU8(files['[Content_Types].xml']).replace(
      'worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      'chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
    ),
  );
  const { workbook, report } = await convertXlsx(zipSync(files));
  expect(workbook.worksheets.map((s) => s.name)).toEqual(['First', 'Last']);
  expect(workbook.worksheets[0].data).toEqual([['first']]);
  expect(workbook.worksheets[1].data).toEqual([[], [null, null, '5.25']]);
  expect(report.worksheets).toBe(2);
  expect(report.warnings).toContainEqual(
    expect.objectContaining({
      code: 'chart-sheet',
      locations: ['Chart'],
      disposition: 'not-imported',
    }),
  );
});

it('SE-XLSX-4.1: an unknown format tag does not invalidate usable currency, locale and date fields', async () => {
  const book = new ExcelJS.Workbook();
  book.properties.date1904 = true;
  const sheet = book.addWorksheet('Fields');
  const masks = ['[$PTS-409]0.00', '[$-681]yyyy-mm-dd', '[$EUR-681]0.00'];
  masks.forEach((code, x) => {
    const cell = sheet.getCell(1, x + 1);
    cell.value = 7;
    cell.numFmt = code;
  });
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0]).toEqual(['7', '1469', '7']);
  expect(workbook.worksheets[0].formats).toEqual({
    A1: { kind: 'number', decimals: 2, locale: 'en-US' },
    B1: { kind: 'date' },
    C1: { kind: 'currency', decimals: 2, currency: 'EUR' },
  });
  expect(
    report.warnings.filter((w) => w.code.startsWith('number-format:')).map((w) => w.code),
  ).toEqual(masks.map((mask) => 'number-format:' + mask));
});

it('SE-XLSX-2.1: exports the resolved text colour of borders, shorthand edges and short hex colours', async () => {
  const workbook = createWorkbook([['visible', 'edges', 'order', 'fraction']]);
  workbook.worksheets[0].style = {
    A1: 'color: #36c; background-color: #abc; border-top: 2px solid currentColor',
    B1: 'color: #44cc77; border: 2px dashed currentColor; border-left: 3px double #f80',
    C1: 'border-top: 1px solid #000; border: 2px solid #369; border-right: none',
    D1: 'border-top: 0.5px solid #000; border-bottom: 0px solid #000; border-left: 0 solid #000',
  };
  const { bytes } = await exportXlsxWithReport(workbook, calculateWorkbook(workbook));
  const sheet = (await loadXlsx(new ExcelJS.Workbook(), bytes)).worksheets[0];
  const a = sheet.getCell('A1'),
    b = sheet.getCell('B1');
  expect(a.font.color?.argb?.toLowerCase()).toBe('ff3366cc');
  expect(a.fill).toMatchObject({ fgColor: { argb: expect.stringMatching(/^ffaabbcc$/i) } });
  expect(a.border.top).toMatchObject({
    style: 'medium',
    color: { argb: expect.stringMatching(/^ff3366cc$/i) },
  });
  for (const side of ['top', 'right', 'bottom'] as const)
    expect(b.border[side]).toMatchObject({
      style: 'mediumDashed',
      color: { argb: expect.stringMatching(/^ff44cc77$/i) },
    });
  expect(sheet.getCell('C1').border.top).toMatchObject({
    style: 'medium',
    color: { argb: expect.stringMatching(/^ff336699$/i) },
  });
  expect(sheet.getCell('C1').border.right?.style).toBeUndefined();
  // A fractional width keeps its edge; only a whole zero width removes it.
  const d = sheet.getCell('D1').border;
  expect(d.top?.style).toBe('thin');
  expect([d.bottom?.style, d.left?.style]).toEqual([undefined, undefined]);
  expect(b.border.left).toMatchObject({
    style: 'double',
    color: { argb: expect.stringMatching(/^ffff8800$/i) },
  });
});

it('SE-XLSX-1.1, SE-XLSX-2.1: an already cancelled conversion skips framing and serialization', async () => {
  const book = createWorkbook([['value']]);
  const toJSON = vi.fn(() => book);
  const signal = AbortSignal.abort('cancelled');
  const capabilities = vi.fn(() => ({ hostFunctions: [] }));
  const options = {
    signal,
    get formulaCapabilities() {
      return capabilities();
    },
  };
  const failure = { name: 'AbortError', code: 'ABORT_ERR', cause: 'cancelled' };
  await expect(importXlsx(new Uint8Array(0), options)).rejects.toMatchObject(failure);
  await expect(
    exportXlsx(Object.assign({}, book, { toJSON }), calculateWorkbook(book), options),
  ).rejects.toMatchObject(failure);
  expect(capabilities).not.toHaveBeenCalled();
  expect(toJSON).not.toHaveBeenCalled();
});

it('SE-XLSX-4.1: month and minute fields use their position when importing the 1904 calendar', async () => {
  const book = new ExcelJS.Workbook();
  book.properties.date1904 = true;
  const sheet = book.addWorksheet('Calendar');
  const masks = ['mmm hh:mm', 'mm hh:mm', 'hh:mm', 'mm:ss', 'h:mm:ss', 'hh:mm mmm'];
  masks.forEach((mask, i) => {
    const cell = sheet.getCell(1, i + 1);
    cell.value = 0.5;
    cell.numFmt = mask;
  });
  const { workbook } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0]).toEqual([
    '1462.5',
    '1462.5',
    '0.5',
    '0.5',
    '0.5',
    '1462.5',
  ]);
  expect(Object.values(workbook.worksheets[0].formats ?? {}).map((f) => f.kind)).toEqual([
    'datetime',
    'datetime',
    'time',
    'time',
    'time',
    'datetime',
  ]);
});

it('SE-XLSX-4.1: exports plain numbers without grouping, and recognizes supported locale case variants', async () => {
  const book = createWorkbook([['1234', '1234']]);
  book.worksheets[0].formats = {
    A1: { kind: 'number', locale: 'de-de' },
    B1: { kind: 'currency', locale: 'de-DE', currency: 'EUR' },
  };
  const { bytes, report } = await exportXlsxWithReport(book, calculateWorkbook(book));
  const sheet = (await loadXlsx(new ExcelJS.Workbook(), bytes)).worksheets[0];
  expect(sheet.getCell('A1').numFmt).toBe('[$-407]0.00');
  expect(sheet.getCell('B1').numFmt).toBe('[$EUR-407]#,##0.00');
  expect(report.warnings.filter((w) => w.code === 'number-format')).toEqual([]);
});

it('SE-XLSX-1.1: reports gradient fills, diagonal borders and shrink-to-fit by cell address', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Styles');
  const cell = sheet.getCell('A1');
  cell.value = 'keep me';
  cell.fill = {
    type: 'gradient',
    gradient: 'angle',
    degree: 45,
    stops: [
      { position: 0, color: { argb: 'FF559911' } },
      { position: 1, color: { argb: 'FF001144' } },
    ],
  };
  cell.border = { diagonal: { up: true, style: 'thin' } };
  cell.alignment = { shrinkToFit: true };
  const { report, workbook } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0]).toEqual(['keep me']);
  expect(report.warnings).toEqual(
    expect.arrayContaining(
      ['diagonal-border', 'gradient-fill', 'shrink-to-fit'].map((code) =>
        expect.objectContaining({ code, locations: ['Styles!A1'], count: 1 }),
      ),
    ),
  );
});

it('SE-XLSX-4.1: identifies grouped, scaled and optional-digit display masks whose values are retained', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Number formats');
  const masks = ['#,##0.00', '0,', '0.##', '0.00', '[$USD-409]#,##0.00'];
  masks.forEach((mask, x) => {
    const cell = sheet.getCell(1, x + 1);
    cell.value = 1234;
    cell.numFmt = mask;
  });
  const { workbook, report } = await convertXlsx(new Uint8Array(await book.xlsx.writeBuffer()));
  expect(workbook.worksheets[0].data[0]).toEqual(masks.map(() => '1234'));
  const losses = report.warnings.filter((w) => w.code.startsWith('number-format:'));
  expect(losses.map((w) => w.code)).toEqual(
    masks.slice(0, 3).map((mask) => 'number-format:' + mask),
  );
});
