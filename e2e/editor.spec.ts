import { expect, test } from '@playwright/test';
import { calculateWorkbook } from '../src/calculation/evaluator.js';
import { createDocumentInsertion } from '../src/document/insertion.js';
import { createWorkbook } from '../src/model/workbook.js';

test('SE-LABS-3.1: a delayed table preview cannot replace a newer live insertion', async ({
  page,
}) => {
  await page.goto('/full.html');
  await page.getByRole('button', { name: 'Calculate on server', exact: true }).click();
  await expect(page.getByRole('status', { name: 'Calculation status' })).toHaveText(
    'Calculated on server',
  );
  let release!: () => void;
  const delay = new Promise<void>((resolve) => {
    release = resolve;
  });
  await page.route(
    '**/api/calculate',
    async (route) => {
      const response = await route.fetch();
      await delay;
      await route.fulfill({ response });
    },
    { times: 1 },
  );
  const tableButton = page.getByRole('button', { name: 'Preview full table' });
  const [tableRequest] = await Promise.all([
    page.waitForRequest('**/api/calculate'),
    tableButton.click(),
  ]);
  const live = page.getByRole('region', { name: 'Inserted live spreadsheet' });
  try {
    await page.getByRole('button', { name: 'Preview live spreadsheet' }).click();
    await expect(live).toBeVisible();
  } finally {
    release();
  }
  await expect.poll(() => tableRequest.failure()).not.toBeNull();
  await expect(tableButton).toBeEnabled();
  await expect(live).toBeVisible();
});

test('SE-UI-1.1: exact examples render in the real grid without browser errors', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto('/full.html');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await expect(editor.getByRole('status', { name: 'Calculation status' })).toHaveText(
    'Calculated on client',
  );
  await expect(editor.locator('td[data-x="1"][data-y="2"]').first()).toHaveText(
    '0.9999999999999999999999999',
  );
  await expect(editor.locator('td[data-x="1"][data-y="3"]').first()).toHaveText('1e-25');
  await expect(editor.locator('td[data-x="2"][data-y="2"]').first()).toHaveText('FALSE');
  expect(errors).toEqual([]);
});

test('SE-UI-2.1, SE-CALC-3.1, SE-LABS-1.1: server mode posts edits and preserves exact values', async ({
  page,
}) => {
  await page.goto('/full.html');
  await page.getByRole('button', { name: 'Calculate on server', exact: true }).click();
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await expect(editor.getByRole('status', { name: 'Calculation status' })).toHaveText(
    'Calculated on server',
  );
  await editor
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .fill('=1-(1-1E-25)');
  const posted = page.waitForEvent('requestfinished', {
    predicate: (request) =>
      request.url().endsWith('/api/calculate') &&
      request.method() === 'POST' &&
      request.postDataJSON().workbook.worksheets[0].data[0][0] === '=1-(1-1E-25)',
  });
  await editor
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .press('Control+Enter');
  const response = await (await posted).response();
  if (!response) throw new Error('The committed calculation did not return a response.');
  expect(response.ok()).toBe(true);
  const body = await response.json();
  expect(body.result.worksheets[0].values[0][0]).toMatchObject({
    numerator: '1',
    denominator: '10000000000000000000000000',
    approximate: false,
  });
  await expect(editor.getByLabel('Calculated cell value')).toHaveText('1e-25');
  await expect(editor.locator('td[data-x="0"][data-y="0"]').first()).toHaveText('1e-25');
});

test('SE-UI-3.1: direct grid edits preserve literals and update dependents', async ({ page }) => {
  await page.goto('/full.html');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  const cell = editor.locator('td[data-x="1"][data-y="1"]').first();
  await expect(cell).toHaveText('1e-25');
  await cell.dblclick();
  const input = cell.getByRole('textbox');
  await input.fill('2E-25');
  await input.press('Enter');
  await expect(cell).toHaveText('2e-25');
  await expect(editor.locator('td[data-x="1"][data-y="3"]').first()).toHaveText('2e-25');
  await cell.dblclick();
  await cell.getByRole('textbox').fill('0.9999999999999999999999999');
  await cell.getByRole('textbox').press('Enter');
  await expect(cell).toHaveText('0.9999999999999999999999999');
});

test('SE-UI-1.1: toolbar edits support undo, redo, and new worksheets', async ({ page }) => {
  await page.goto('/full.html');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await editor.getByRole('textbox', { name: 'Cell value or formula', exact: true }).fill('=1/3*3');
  await editor
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .press('Control+Enter');
  await expect(editor.getByLabel('Calculated cell value')).toHaveText('1');
  await editor.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(editor.getByLabel('Calculated cell value')).toHaveText('Example');
  await editor.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(editor.getByLabel('Calculated cell value')).toHaveText('1');
  await editor.getByRole('button', { name: 'Add worksheet', exact: true }).click();
  await expect(editor.getByRole('tab', { name: 'Sheet3', exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await editor
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .fill('=Calculations!B2*3');
  await editor
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .press('Control+Enter');
  await expect(editor.getByLabel('Calculated cell value')).toHaveText('3e-25');
});

test('SE-DOC-2.1, SE-UI-3.1, SE-LABS-1.1: inserts ordinary tables and isolated live spreadsheets', async ({
  page,
}) => {
  await page.goto('/full.html');
  await page.getByRole('button', { name: 'Preview full table', exact: true }).click();
  const table = page.getByRole('table', { name: 'Inserted document table' });
  await expect(table).toContainText('0.9999999999999999999999999');
  await expect(table).toContainText('≈1.4142135623730950488016887242097');
  await page.getByRole('button', { name: 'Preview live spreadsheet', exact: true }).click();
  const embedded = page.getByRole('region', { name: 'Inserted live spreadsheet', exact: true });
  await expect(embedded.getByRole('status', { name: 'Calculation status' })).toHaveText(
    'Calculated on client',
  );
  await embedded
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .fill('=1/3*3');
  await embedded
    .getByRole('textbox', { name: 'Cell value or formula', exact: true })
    .press('Control+Enter');
  await expect(embedded.getByLabel('Calculated cell value')).toHaveText('1');
  const source = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  const first = source.locator('td[data-x="0"][data-y="0"]').first();
  await expect(first).toHaveText('Example');

  await page.getByRole('button', { name: 'Preview live spreadsheet', exact: true }).click();
  await expect(embedded.getByLabel('Calculated cell value')).toHaveText('Example');

  await page.getByRole('button', { name: 'Preview full table', exact: true }).click();
  await expect(embedded).toHaveCount(0);
  await first.click();
  await page.keyboard.press('ArrowRight');
  await expect(source.getByRole('textbox', { name: 'Selected cell or range' })).toHaveValue('B1');
});

test('SE-CALC-1.1: display precision never changes exact comparison results', async ({ page }) => {
  await page.goto('/full.html');
  await page.getByRole('textbox', { name: 'Display significant digits', exact: true }).fill('3');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await expect(editor.locator('td[data-x="1"][data-y="2"]').first()).toHaveText('1');
  await expect(editor.locator('td[data-x="2"][data-y="2"]').first()).toHaveText('FALSE');
});

test('SE-UI-2.1: a failed server request is visible and never falls back locally', async ({
  page,
}) => {
  await page.goto('/full.html');
  await page.route('**/api/calculate', (route) =>
    route.fulfill({ status: 503, body: 'Unavailable' }),
  );
  await page.getByRole('button', { name: 'Calculate on server', exact: true }).click();
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await expect(editor.getByRole('alert')).toContainText('503');
  await expect(editor.locator('td[data-x="1"][data-y="2"]').first()).toHaveText('Unavailable');
  await expect(
    editor.getByRole('button', { name: 'Insert as document table', exact: true }),
  ).toBeDisabled();
});

test('SE-DOC-1.1: captured HTML displays every line and repeated spaces of a text cell', async ({
  page,
}) => {
  const text = 'First  line\nNext\tcolumn  <literal>';
  const workbook = createWorkbook([[text]]);
  const capture = createDocumentInsertion(workbook, calculateWorkbook(workbook), { mode: 'table' });
  if (capture.kind !== 'table') throw new Error('Expected a table.');
  await page.setContent(capture.html);
  expect(await page.getByRole('cell').innerText()).toBe(text);
});

test('SE-DOC-2.1: full table captures cells beyond the sample and live insertion opens its selected range', async ({
  page,
}) => {
  await page.goto('/full.html');
  const source = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  const location = source.getByRole('textbox', { name: 'Selected cell or range' });
  await location.fill('D8');
  await location.press('Enter');
  const formula = source.getByRole('textbox', { name: 'Cell value or formula' });
  await formula.fill('Outside the sample');
  await formula.press('Control+Enter');
  await page.getByRole('button', { name: 'Preview full table' }).click();
  const table = page.getByRole('table', { name: 'Inserted document table' });
  await expect(table.getByRole('row')).toHaveCount(8);
  await expect(table.getByRole('row').last().getByRole('cell').nth(3)).toHaveText(
    'Outside the sample',
  );

  await source.getByRole('tab', { name: 'Inputs', exact: true }).click();
  await location.fill('B2:C3');
  await location.press('Enter');
  await source.getByRole('button', { name: 'Insert as live spreadsheet', exact: true }).click();
  const embedded = page.getByRole('region', { name: 'Inserted live spreadsheet' });
  await expect(embedded.getByRole('tab', { name: 'Inputs', exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await expect(embedded.getByRole('textbox', { name: 'Selected cell or range' })).toHaveValue(
    'B2:C3',
  );
});

test('SE-DOC-2.1: previewing a historical workbook captures the visible version', async ({
  page,
}) => {
  await page.goto('/full.html');
  const source = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await source.getByRole('button', { name: 'History', exact: true }).click();
  await source.getByRole('textbox', { name: 'Version name', exact: true }).fill('Original example');
  await source.getByRole('button', { name: 'Save version', exact: true }).click();
  const saved = source.getByText('Original example', { exact: true });
  await expect(saved).toBeVisible();
  const formula = source.getByRole('textbox', { name: 'Cell value or formula' });
  await formula.fill('Current workbook');
  await formula.press('Control+Enter');
  await expect(source.getByLabel('Calculated cell value')).toHaveText('Current workbook');
  await saved.click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'View this version', exact: true }).click();
  await expect(formula).toHaveValue('Example');
  await page.getByRole('button', { name: 'Preview full table' }).click();
  const table = page.getByRole('table', { name: 'Inserted document table' });
  await expect(table.getByRole('cell').first()).toHaveText('Example');
  await page.getByRole('button', { name: 'Preview live spreadsheet' }).click();
  const embedded = page.getByRole('region', { name: 'Inserted live spreadsheet' });
  await expect(embedded.getByLabel('Calculated cell value')).toHaveText('Example');
});

test('SE-DOC-1.1: importing captured HTML preserves CR, CRLF and literal entity text', async ({
  page,
}) => {
  const text = 'CR\rCRLF\r\nLF\nLiteral &#13;';
  const workbook = createWorkbook([[text]]);
  const capture = createDocumentInsertion(workbook, calculateWorkbook(workbook), { mode: 'table' });
  if (capture.kind !== 'table') throw new Error('Expected a table.');
  await page.setContent(capture.html);
  expect(await page.getByRole('cell').textContent()).toBe(text);
});
