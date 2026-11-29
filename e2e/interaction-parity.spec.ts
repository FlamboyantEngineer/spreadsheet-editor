import { expect, type Page, test } from '@playwright/test';
import ExcelJS from 'exceljs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { requireDefined } from '../src/model/require-defined.js';
const source = (page: Page) =>
  page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
async function open(page: Page) {
  await page.goto('/full.html');
  await expect(source(page).locator('td[data-x="1"][data-y="1"]').first()).toHaveText('1e-25');
}

test('SE-CHROME-4.1 and SE-CHROME-5.1: resize previews, cancel, zoom and undo preserve the engine root', async ({
  page,
}) => {
  await open(page);
  const editor = source(page);
  const root = await editor.locator('[data-jspreadsheet-host]').elementHandle();
  const cell = editor.locator('td[data-x="0"][data-y="0"]').first();
  await cell.click();
  await editor.getByRole('button', { name: 'Bold selection', exact: true }).click();
  expect(await requireDefined(root).evaluate((element) => element.isConnected)).toBe(true);
  const header = editor.locator('thead td[data-x="0"]').first();
  const before = await header.boundingBox();
  await page.mouse.move(
    requireDefined(before).x + requireDefined(before).width - 1,
    requireDefined(before).y + 10,
  );
  await page.mouse.down();
  await page.mouse.move(
    requireDefined(before).x + requireDefined(before).width + 39,
    requireDefined(before).y + 10,
  );
  await expect
    .poll(async () => requireDefined(await header.boundingBox()).width)
    .toBeGreaterThan(requireDefined(before).width + 30);
  await page.keyboard.press('Escape');
  await page.mouse.up();
  await expect
    .poll(async () => requireDefined(await header.boundingBox()).width)
    .toBeCloseTo(requireDefined(before).width, 0);
  await editor
    .getByRole('group', { name: 'Spreadsheet zoom', exact: true })
    .getByRole('button', { name: 'Zoom in', exact: true })
    .click();
  await header.scrollIntoViewIfNeeded();
  const zoomed = requireDefined(await header.boundingBox());
  await page.mouse.move(zoomed.x + zoomed.width - 1, zoomed.y + 10);
  await page.mouse.down();
  await page.mouse.move(zoomed.x + zoomed.width + 49, zoomed.y + 10);
  await page.mouse.up();
  await expect
    .poll(async () => requireDefined(await header.boundingBox()).width)
    .toBeCloseTo(zoomed.width + 50, 0);
  expect(await requireDefined(root).evaluate((element) => element.isConnected)).toBe(true);
  await editor.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect
    .poll(async () => requireDefined(await header.boundingBox()).width)
    .toBeCloseTo(zoomed.width, 0);
});

test('SE-CHROME-4.1: losing pointer capture rolls back a header resize', async ({ page }) => {
  await open(page);
  const editor = source(page);
  const surface = editor.getByRole('group', { name: 'Workbook grid', exact: true });
  const header = editor.locator('thead td[data-x="0"]').first();
  await header.scrollIntoViewIfNeeded();
  const before = requireDefined(await header.boundingBox());
  // Transfer capture to the enclosing editor, as another pointer interaction can.
  await surface.evaluate((element) =>
    element.addEventListener(
      'gotpointercapture',
      (event) => {
        if (event instanceof PointerEvent)
          element.parentElement?.setPointerCapture(event.pointerId);
      },
      { once: true },
    ),
  );
  const x = before.x + before.width - 1,
    y = before.y + 10;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + 30, y);
  await page.mouse.move(x + 40, y);
  await page.mouse.up();
  await expect
    .poll(async () => requireDefined(await header.boundingBox()).width)
    .toBeCloseTo(before.width, 0);
});

test('SE-CHROME-4.1: native formula completion and reference picking', async ({ page }) => {
  await open(page);
  const editor = source(page),
    cell = editor.locator('td[data-x="1"][data-y="1"]').first();
  await cell.dblclick();
  const input = cell.getByRole('textbox');
  await input.fill('=SUMI');
  await expect(page.getByRole('listbox', { name: 'Formula functions' })).toBeVisible();
  await input.press('Enter');
  await expect(input).toHaveValue('=SUMIF(');
  await input.fill('=');
  const pickedCell = editor.locator('td[data-x="0"][data-y="1"]').first();
  const box = requireDefined(await pickedCell.boundingBox());
  await page.mouse.move(box.x + 10, box.y + 10);
  await page.mouse.down();
  const grid = editor.getByRole('group', { name: 'Workbook grid', exact: true });
  // A second touch ending while the first holds the range cannot insert its reference.
  await grid.dispatchEvent('pointerup', { pointerId: 471, pointerType: 'touch' });
  await expect(input).toHaveValue('=');
  await page.mouse.up();
  await expect(input).toHaveValue('=A2');
  await input.press('Escape');
  await expect(cell).toHaveText('1e-25');
});

test('SE-CHROME-4.1 and collaboration: reviewer controls and advisory peer locks', async ({
  page,
}) => {
  await open(page);
  const editor = source(page);
  await page.getByRole('button', { name: 'Show collaborator lock', exact: true }).click();
  await editor.locator('td[data-x="1"][data-y="1"]').first().dblclick();
  await expect(editor.locator('.se-editor__grid-surface input')).toHaveCount(0);
  await expect(editor.getByRole('status').filter({ hasText: 'Morgan' })).toBeVisible();
  await expect(editor.getByRole('group', { name: 'Active collaborators' })).toBeVisible();
  await page.getByRole('button', { name: 'Reviewer permissions', exact: true }).click();
  await expect(editor).toHaveAttribute('data-mode', 'review');
  await expect(editor.getByRole('button', { name: 'Save', exact: true })).toBeDisabled();
  await expect(editor.getByRole('button', { name: 'Add worksheet', exact: true })).toBeDisabled();
  await editor.locator('td[data-x="0"][data-y="1"]').first().click({ button: 'right' });
  await expect(
    page.getByRole('menuitem', { name: 'Insert rows above', exact: true }),
  ).toHaveAttribute('aria-disabled', 'true');
});

test('SE-XLSX-1.1 and SE-XLSX-2.1: import preview ignores caches, cancellation preserves the workbook, export uses captured results', async ({
  page,
}) => {
  const document = new ExcelJS.Workbook(),
    sheet = document.addWorksheet('Imported');
  sheet.getCell('A1').value = '0.9999999999999999999999999';
  sheet.getCell('B1').value = { formula: '1-A1', result: 999 };
  sheet.getCell('A2').value = { richText: [{ text: 'Example' }] };
  sheet.getCell('C1').value = 1;
  const parts = unzipSync(new Uint8Array(await document.xlsx.writeBuffer()));
  const path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(
    strFromU8(parts[path]).replace('<c r="C1"><v>1</v>', '<c r="C1" t="d"><v>2024-02-29</v>'),
  );
  const bytes = Buffer.from(zipSync(parts));
  await open(page);
  const editor = source(page);
  async function prepare() {
    await editor.getByRole('menuitem', { name: 'File', exact: true }).click();
    await page.getByRole('menuitem', { name: 'Import Excel…', exact: true }).click();
    const dialog = page.getByRole('dialog', { name: 'Import Excel workbook', exact: true });
    await dialog.locator('input[type=file]').setInputFiles({
      name: 'sample.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: bytes,
    });
    const preview = dialog.getByRole('region', { name: 'Excel import preview', exact: true });
    await expect(preview.locator('td[data-x="1"][data-y="0"]').first()).toHaveText('1e-25');
    await expect(dialog).toContainText('Rich text');
    await expect(dialog.getByRole('listitem').filter({ hasText: 'ISO date' })).toContainText(
      'Stored value',
    );
    return dialog;
  }
  const first = await prepare();
  await first.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(editor.locator('td[data-x="1"][data-y="1"]').first()).toHaveText('1e-25');
  const second = await prepare();
  await second.getByRole('button', { name: 'Replace workbook', exact: true }).click();
  await expect(editor.getByRole('tab', { name: 'Imported', exact: true })).toBeVisible();
  const remainder = editor.locator('td[data-x="3"][data-y="0"]').first();
  await remainder.dblclick();
  await remainder.getByRole('textbox').fill('=7%3');
  await remainder.getByRole('textbox').press('Enter');
  await expect(remainder).toHaveText('1');
  await expect(editor.locator('td[data-x="1"][data-y="0"]').first()).toHaveText('1e-25');
  await editor.getByRole('menuitem', { name: 'File', exact: true }).click();
  const exported = page.waitForResponse((response) => response.url().endsWith('/api/xlsx/export'));
  await page.getByRole('menuitem', { name: 'Export to Excel', exact: true }).click();
  const response = await exported;
  expect(response.ok()).toBe(true);
  const warning = page
    .getByRole('region', { name: 'Excel export' })
    .getByRole('listitem')
    .filter({ hasText: 'Imported!D1' });
  await expect(warning).toContainText('Stored value');
  await expect(warning).toContainText('remainder');
  const downloading = page.waitForEvent('download');
  await page.getByRole('link', { name: 'Download workbook.xlsx', exact: true }).click();
  const download = await downloading;
  const stream = await download.createReadStream();
  const chunks: Buffer[] = [];
  for await (const chunk of stream) chunks.push(Buffer.from(chunk));
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(Buffer.concat(chunks) as never);
  expect(result.worksheets[0].getCell('D1').value).toBe(1);
  expect(result.worksheets[0].getCell('B1').formula).toBe('1-A1');
  expect(result.worksheets[0].getCell('B1').result).toBe(1e-25);
  const binary = await page.request.post(response.url(), {
    data: response.request().postDataJSON(),
  });
  expect(binary.headers()['content-type']).toBe(
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  );
  const direct = new ExcelJS.Workbook();
  await direct.xlsx.load((await binary.body()) as never);
  expect(direct.worksheets[0].getCell('D1').value).toBe(1);
  await expect(
    page.getByRole('link', { name: 'Download workbook.xlsx', exact: true }),
  ).toBeVisible();
});

test('SE-CHROME-4.1: border grid and header dialogs retain selection and keyboard ownership', async ({
  page,
}) => {
  await open(page);
  const editor = source(page),
    cell = editor.locator('td[data-x="1"][data-y="1"]').first();
  await cell.click();
  await editor.getByRole('button', { name: 'Borders', exact: true }).click();
  const borders = page.getByRole('menu', { name: 'Borders', exact: true });
  await expect(borders.getByRole('menuitem')).toHaveCount(7);
  await borders.getByRole('menuitem', { name: 'Top borders', exact: true }).click();
  await expect(cell).toHaveCSS('border-top-style', 'solid');
  const row = editor.locator('tbody td.jss_row[data-y="1"]').first();
  await row.click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'Row height…', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Row height', exact: true });
  const size = dialog.getByRole('textbox', { name: 'Size in pixels', exact: true });
  await size.fill('0');
  await expect(dialog.getByRole('button', { name: 'Apply', exact: true })).toBeDisabled();
  await expect(dialog.getByRole('alert')).toContainText('positive');
  await size.fill('34.5');
  await dialog.getByRole('button', { name: 'Apply', exact: true }).click();
  await expect
    .poll(async () => requireDefined(await row.boundingBox()).height)
    .toBeCloseTo(34.5, 0);
  await expect(cell).toHaveText('1e-25');
  await row.click();
  await page.keyboard.press('Delete');
  await expect(editor.locator('td[data-x="0"][data-y="1"]').first()).toHaveText('Near one');
});

test('SE-ADAPTERS-5.1: saved history opens read-only through context action and returns to current', async ({
  page,
}) => {
  await open(page);
  const editor = source(page);
  // Save keeps a change: the session saves nothing for an unchanged workbook (SE-SESSION-1.2).
  await editor.getByRole('textbox', { name: 'Cell value or formula', exact: true }).fill('5');
  await editor.getByRole('button', { name: 'Save', exact: true }).click();
  await editor.getByRole('button', { name: 'History', exact: true }).click();
  const versions = editor.getByRole('button').filter({ hasText: 'Saved automatically' });
  await expect(versions).toHaveCount(2);
  const latest = versions.first();
  await latest.click();
  await expect(editor.locator('.se-editor__historical')).toHaveCount(0);
  await latest.click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'View this version', exact: true }).click();
  await expect(editor).toHaveAttribute('data-mode', 'read');
  await expect(editor.locator('.se-editor__historical')).toContainText('read-only');
  await expect(editor.getByRole('button', { name: 'Save', exact: true })).toBeDisabled();
  await editor.getByRole('button', { name: 'View current version', exact: true }).click();
  await expect(editor).toHaveAttribute('data-mode', 'author');
  await expect(editor.locator('.se-editor__historical')).toHaveCount(0);
});

test('SE-REVIEW-1.1: comment single-click opens a bubble while double-click keeps native cell editing', async ({
  page,
}) => {
  await open(page);
  const cell = source(page).locator('td[data-x="1"][data-y="2"]').first();
  await cell.click();
  const thread = page.getByRole('group', { name: 'Comment thread Calculations!B3', exact: true });
  await expect(thread).toBeVisible();
  await expect(thread).toContainText('Keep this value distinct from 1');
  await page.keyboard.press('Escape');
  await expect(thread).not.toBeVisible();
  await cell.dblclick();
  await expect(cell.getByRole('textbox')).toHaveValue('=1-B2');
  await cell.getByRole('textbox').press('Escape');
  await expect(cell).toHaveText('0.9999999999999999999999999');
});

test('SE-LABS-3.1: a delayed first export leaves the newer workbook download available', async ({
  page,
}) => {
  await open(page);
  const editor = source(page);
  async function chooseExport() {
    await editor.getByRole('menuitem', { name: 'File', exact: true }).click();
    await page.getByRole('menuitem', { name: 'Export to Excel', exact: true }).click();
  }
  let release!: () => void;
  const delay = new Promise<void>((resolve) => {
    release = resolve;
  });
  await page.route(
    '**/api/xlsx/export',
    async (route) => {
      const response = await route.fetch();
      await delay;
      await route.fulfill({ response });
    },
    { times: 1 },
  );
  const [first] = await Promise.all([page.waitForRequest('**/api/xlsx/export'), chooseExport()]);
  const download = page.getByRole('link', { name: 'Download workbook.xlsx', exact: true });
  try {
    const formula = editor.getByRole('textbox', { name: 'Cell value or formula', exact: true });
    await formula.fill('=7%3');
    await formula.press('Control+Enter');
    await expect(editor.getByLabel('Calculated cell value')).toHaveText('1');
    await chooseExport();
    await expect(download).toBeVisible();
    await expect(page.getByRole('region', { name: 'Excel export' })).toContainText('remainder');
  } finally {
    release();
  }
  await expect.poll(() => first.failure()).not.toBeNull();
  await expect(page.getByRole('region', { name: 'Excel export' })).toContainText('remainder');
});

test('SE-UI-1.1: a native fill crossing a peer lock preserves every destination', async ({
  page,
}) => {
  await open(page);
  const editor = source(page);
  const cells = [0, 1, 2, 3].map((x) => editor.locator(`td[data-x="${x}"][data-y="1"]`).first());
  const values = await Promise.all(cells.map((cell) => cell.textContent()));
  const lock = page.getByRole('button', { name: 'Show collaborator lock', exact: true });
  const undo = editor.getByRole('button', { name: 'Undo', exact: true });
  async function fill() {
    await cells[0].click();
    const handle = requireDefined(await editor.locator('.jss_corner').boundingBox());
    const end = requireDefined(await cells[3].boundingBox());
    await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
    await page.mouse.down();
    await page.mouse.move(end.x + end.width / 2, end.y + end.height / 2, { steps: 8 });
    await page.mouse.up();
  }
  await lock.click();
  await fill();
  await expect(editor.getByRole('status').filter({ hasText: 'Morgan' })).toBeVisible();
  for (const [index, cell] of cells.entries()) await expect(cell).toHaveText(values[index] ?? '');
  await expect(undo).toBeDisabled();
  await lock.click();
  await fill();
  for (const cell of cells) await expect(cell).toHaveText(requireDefined(values[0]));
  await undo.click();
  for (const [index, cell] of cells.entries()) await expect(cell).toHaveText(values[index] ?? '');
});
