import { expect, type Locator, type Page, test } from '@playwright/test';
import { requireDefined } from '../src/model/require-defined.js';

test.use({ viewport: { width: 1440, height: 1000 } });

const cellAt = (editor: Locator, x: number, y: number) =>
  editor.locator(`td[data-x="${x}"][data-y="${y}"]`).first();

async function fill(page: Page, editor: Locator, first: Locator, last: Locator) {
  await first.click();
  const handle = requireDefined(await editor.locator('.jss_corner').boundingBox());
  const end = requireDefined(await last.boundingBox());
  await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
  await page.mouse.down();
  await page.mouse.move(end.x + end.width / 2, end.y + end.height / 2, { steps: 8 });
  await page.mouse.up();
}

test('SE-UI-1.1: native fill preserves logical values, formula references and exact inputs', async ({
  page,
}) => {
  await page.goto('/full.html');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await editor.getByRole('menuitem', { name: 'File', exact: true }).click();
  await page.getByRole('menuitem', { name: /^Import CSV or workbook JSON/ }).click();
  await page.getByRole('textbox', { name: 'CSV or workbook JSON', exact: true }).fill(
    JSON.stringify({
      schemaVersion: 1,
      worksheets: [
        {
          id: 'typed',
          name: 'Typed',
          data: [
            [true, null, null, '=ISLOGICAL(C1)'],
            ['="A1"&$A$8&b$8'],
            ['90071992547409931234'],
            ['1', null, null, '=C4*3'],
            ['90071992547409931234'],
            [null, '=A6-A5'],
            [],
            ['1'],
            [null, '=A9=A8'],
          ],
          inputValues: {
            A4: { kind: 'number', numerator: '7', denominator: '3', approximate: false },
            A8: {
              kind: 'number',
              numerator: '5',
              denominator: '2',
              approximate: false,
              dimension: [1, 0, 0, 0, 0, 0, 0],
            },
          },
        },
      ],
    }),
  );
  await page.getByRole('button', { name: 'Import', exact: true }).click();
  const cell = (x: number, y: number) => cellAt(editor, x, y);
  const raw = editor.getByRole('textbox', { name: 'Cell value or formula', exact: true });
  await fill(page, editor, cell(0, 0), cell(2, 0));
  await expect(cell(3, 0)).toHaveText('TRUE');
  await cell(1, 0).click();
  await editor.locator('.jss_corner').dblclick();
  await expect(cell(1, 1)).toHaveText('TRUE');
  for (const y of [1, 2, 3]) await fill(page, editor, cell(0, y), cell(2, y));
  await cell(2, 1).click();
  await expect(raw).toHaveValue('="A1"&$A$8&D$8');
  await cell(2, 2).click();
  await expect(raw).toHaveValue('90071992547409931234');
  await expect(cell(3, 3)).toHaveText('7');
  await fill(page, editor, cell(0, 4), cell(0, 6));
  await expect(cell(1, 5)).toHaveText('1');
  await cell(0, 6).click();
  await expect(raw).toHaveValue('90071992547409931236');
  await fill(page, editor, cell(0, 7), cell(0, 9));
  await expect(cell(1, 8)).toHaveText('TRUE');
  await cell(0, 9).click();
  await expect(raw).toHaveValue('1');
});

test('SE-UI-1.1: double-clicking the fill handle on the last row is harmless', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto('/full.html');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  const last = editor.locator('tbody tr[data-y]').last().locator('td[data-x="0"]');
  await last.click();
  await editor.locator('.jss_corner').dblclick();
  expect(errors).toEqual([]);
  await expect(last).toHaveClass(/highlight-selected/);
});
