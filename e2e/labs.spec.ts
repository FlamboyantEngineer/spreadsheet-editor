import { expect, test } from '@playwright/test';

test('SE-LABS-3.1: index links to three independent editor configurations', async ({ page }) => {
  await page.goto('/');
  await expect(page.getByRole('heading', { name: 'Spreadsheet editor labs' })).toBeVisible();
  for (const [name, chrome] of [
    ['Minimal', 'minimal'],
    ['Embedded in an app', 'embedded'],
    ['Full editor', 'full'],
  ]) {
    await page.getByRole('link', { name, exact: true }).click();
    const editor = page.locator('.se-editor').first();
    await expect(editor).toHaveAttribute('data-chrome', chrome);
    await expect(editor.locator('td[data-x="0"][data-y="1"]').first()).toBeVisible();
    await expect(editor.getByRole('menubar')).toHaveCount(chrome === 'full' ? 1 : 0);
    await expect(
      editor.getByRole('textbox', { name: 'Cell value or formula', exact: true }),
    ).toHaveCount(chrome === 'minimal' ? 0 : 1);
    await page.getByRole('link', { name: 'All labs', exact: true }).click();
  }
});

test('SE-LABS-3.1: stylesheet and theme choices follow navigation', async ({ page }) => {
  await page.goto('/?theme=dark');
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await page.getByRole('link', { name: 'Minimal', exact: true }).click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await page.getByRole('combobox', { name: 'Stylesheet', exact: true }).selectOption('none');
  await expect(page.locator('html')).toHaveAttribute('data-lab-stylesheet', 'none');
  await expect(page.locator('#ui-lab-stylesheet')).toHaveCount(0);
  const cell = page.locator('td[data-x="1"][data-y="1"]').first();
  await cell.dblclick();
  await cell.getByRole('textbox').fill('8');
  await cell.getByRole('textbox').press('Enter');
  await expect(page.locator('td[data-x="3"][data-y="1"]').first()).toHaveText('4');
});

test('SE-LABS-4.1: shared shadow-root bar applies and remembers custom styles and theme attributes', async ({
  page,
}) => {
  await page.route('**/custom-lab.css', (route) =>
    route.fulfill({
      contentType: 'text/css',
      body: 'select, button, input { display: none !important; }',
    }),
  );
  await page.goto('/full.html?theme=dark');
  const bar = page.locator('#lab-chrome');
  expect(await bar.evaluate((host) => !!host.shadowRoot)).toBe(true);
  await bar.getByRole('combobox', { name: 'Stylesheet', exact: true }).selectOption('custom');
  await bar.getByRole('textbox', { name: 'Stylesheet URL', exact: true }).fill('/custom-lab.css');
  await bar.getByRole('button', { name: 'Apply', exact: true }).click();
  await expect(page.locator('html')).toHaveAttribute('data-lab-stylesheet-state', 'loaded');
  await expect(bar.getByRole('combobox', { name: 'Stylesheet', exact: true })).toBeVisible();
  await bar.getByRole('radio', { name: 'Custom', exact: true }).click();
  await bar.getByRole('textbox', { name: 'Theme value', exact: true }).fill('night');
  await bar.getByRole('textbox', { name: 'on', exact: true }).fill('data-appearance');
  await bar.getByRole('textbox', { name: 'on', exact: true }).press('Enter');
  await expect(page.locator('html')).toHaveAttribute('data-appearance', 'night');
  await expect(page.locator('html')).not.toHaveAttribute('data-theme');
  await bar.getByRole('link', { name: 'All labs', exact: true }).click();
  await expect(page.getByRole('link', { name: 'Minimal', exact: true })).toHaveAttribute(
    'href',
    /themeAttribute=data-appearance/,
  );
  await page.goto('/minimal.html');
  await expect(page.locator('html')).toHaveAttribute('data-appearance', 'night');
  await expect(page.locator('#ui-lab-stylesheet')).toHaveAttribute('href', '/custom-lab.css');
  await expect(bar.getByRole('textbox', { name: 'Theme value', exact: true })).toHaveValue('night');
});

test('SE-LABS-4.2: the shadcn/ui stylesheet redraws the chrome and keeps the grid measurements', async ({
  page,
}) => {
  const measure = async () => {
    const editor = page.locator('.se-editor').first();
    await expect(editor.locator('td[data-x="1"][data-y="1"]').first()).toBeVisible();
    return editor.evaluate((root) => {
      const box = (selector: string) => {
        const element = root.querySelector(selector);
        if (!element) throw new Error(`No ${selector}`);
        const { width, height } = element.getBoundingClientRect();
        return { width, height };
      };
      const style = getComputedStyle(root);
      return {
        cell: box('td[data-x="1"][data-y="1"]'),
        header: box('thead td[data-x="1"]'),
        radius: style.borderTopLeftRadius,
        background: style.backgroundColor,
      };
    });
  };
  await page.goto('/full.html?theme=light');
  await expect(page.locator('html')).toHaveAttribute('data-ui-scale', 'compact');
  const reference = await measure();
  await page
    .locator('#lab-chrome')
    .getByRole('combobox', { name: 'Stylesheet', exact: true })
    .selectOption('shadcn');
  await expect(page.locator('html')).toHaveAttribute('data-lab-stylesheet-state', 'loaded');
  await expect(page.locator('#ui-lab-stylesheet')).toHaveAttribute('href', '/shadcn.css');
  const shadcn = await measure();
  expect(shadcn.cell).toEqual(reference.cell);
  expect(shadcn.header).toEqual(reference.header);
  expect(shadcn.radius).not.toBe(reference.radius);
  await page.getByRole('radio', { name: 'Dark', exact: true }).click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  const dark = await measure();
  expect(dark.background).not.toBe(shadcn.background);
  expect(dark.cell).toEqual(reference.cell);
});

test('SE-LABS-4.2: the shadcn/ui stylesheet keeps the worksheet bar flush under the grid', async ({
  page,
}) => {
  await page.goto('/minimal.html?stylesheet=shadcn&theme=light');
  const editor = page.locator('.se-editor').first();
  await expect(editor.locator('td[data-x="1"][data-y="1"]').first()).toBeVisible();
  const gap = await editor.evaluate((root) => {
    const panel = root.querySelector('.se-editor__worksheet-panel');
    const sheets = root.querySelector('.se-editor__sheets');
    if (!panel || !sheets) throw new Error('The worksheet panel or bar was missing');
    return sheets.getBoundingClientRect().top - panel.getBoundingClientRect().bottom;
  });
  expect(gap).toBe(0);
});

test('SE-LABS-4.1: system theme follows browser changes and labs work when storage is refused', async ({
  page,
}) => {
  await page.addInitScript(() =>
    Object.defineProperty(window, 'localStorage', {
      get() {
        throw new DOMException('Storage unavailable', 'SecurityError');
      },
    }),
  );
  await page.emulateMedia({ colorScheme: 'dark' });
  await page.goto('/minimal.html');
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await page.emulateMedia({ colorScheme: 'light' });
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'light');
  await page.getByRole('radio', { name: 'Dark', exact: true }).click();
  await page.emulateMedia({ colorScheme: 'light' });
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await expect(page.locator('td[data-x="0"][data-y="1"]').first()).toHaveText('Apples');
});

test('SE-LABS-4.1: the head bootstrap applies settings without waiting for the editor bundle', async ({
  page,
}) => {
  await page.route('**/labs.js', (route) => route.abort());
  await page.goto('/minimal.html?stylesheet=unstyled&theme=dark');
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await expect(page.locator('html')).toHaveAttribute('data-lab-stylesheet', 'none');
  await expect(page.locator('#ui-lab-stylesheet')).toHaveCount(0);
  await expect(page).toHaveURL(/stylesheet=none/);
});

for (const width of [1440, 768, 390]) {
  test(`SE-CHROME-4.1: formula and toolbar layout stays within ${width}px`, async ({ page }) => {
    await page.setViewportSize({ width, height: 1000 });
    await page.goto('/full.html');
    const editor = page.locator('.se-editor').first();
    await expect(editor.locator('td[data-x="0"][data-y="0"]').first()).toBeVisible();
    const measurements = await editor.evaluate((root) => {
      const rect = (selector: string) => {
        const element = root.querySelector(selector);
        if (!element) throw new Error(`No ${selector}`);
        return element.getBoundingClientRect();
      };
      const bar = rect('.se-editor__formula-bar');
      const toolbar = rect('.se-editor__toolbar');
      const input = rect('.se-editor__formula-input textarea');
      const output = rect('output[aria-label="Calculated cell value"]');
      return {
        bar: bar.height,
        toolbar: toolbar.height,
        input: input.width,
        inputSpace: rect('.se-editor__formula-input').width,
        overlap:
          input.right > output.left && input.bottom > output.top && input.top < output.bottom,
        overflow: document.documentElement.scrollWidth > innerWidth,
      };
    });
    expect(measurements.bar).toBeLessThan(75);
    expect(measurements.toolbar).toBeLessThan(48);
    expect(measurements.input).toBeGreaterThan(80);
    expect(measurements.input).toBeGreaterThan(measurements.inputSpace * 0.95);
    expect(measurements.overlap).toBe(false);
    expect(measurements.overflow).toBe(false);
    await editor
      .getByRole('textbox', { name: 'Cell value or formula', exact: true })
      .fill('=1-(1-1E-25)');
    await editor
      .getByRole('textbox', { name: 'Cell value or formula', exact: true })
      .press('Control+Enter');
    await expect(editor.getByLabel('Calculated cell value')).toHaveText('1e-25');
  });
}

test('SE-CHROME-4.1: formula cancellation and reference picking preserve authored cells', async ({
  page,
}) => {
  await page.goto('/full.html');
  const editor = page.locator('.se-editor').first(),
    input = editor.getByRole('textbox', { name: 'Cell value or formula', exact: true });
  await input.fill('=');
  await editor.locator('td[data-x="1"][data-y="1"]').first().click();
  await expect(input).toHaveValue('=B2');
  await expect(editor.locator('.se-editor__reference-outline')).toHaveCount(1);
  await input.press('Escape');
  await expect(input).toHaveValue('Example');
  await expect(editor.locator('td[data-x="0"][data-y="0"]').first()).toHaveText('Example');
  await expect(editor.locator('.se-editor__reference-outline')).toHaveCount(0);
  await input.fill('=2+3');
  await input.press('Enter');
  await expect(editor.locator('td[data-x="0"][data-y="0"]').first()).toHaveText('5');
  await expect(
    editor.getByRole('textbox', { name: 'Selected cell or range', exact: true }),
  ).toHaveValue('A2');
});

test('SE-LABS-3.1, SE-CHROME-7.1: dark grid uses the active theme and compact controls show their values', async ({
  page,
}) => {
  await page.goto('/full.html?theme=dark');
  const editor = page.locator('.se-editor').first();
  const cell = editor.locator('td[data-x="1"][data-y="1"]').first();
  await expect(cell).toHaveCSS('background-color', 'rgb(13, 17, 23)');
  await expect(cell).toHaveCSS('color', 'rgb(240, 246, 252)');
  await expect(editor.locator('thead td[data-x="1"]').first()).toHaveCSS(
    'background-color',
    'rgb(21, 27, 35)',
  );
  await expect(editor.getByRole('textbox', { name: 'Font size', exact: true })).toHaveValue('12');
  expect(
    await editor
      .locator('.se-editor__font-size .ui-number-field__input')
      .evaluate((element) => element.clientWidth),
  ).toBeGreaterThan(14);
});

test('SE-LABS-3.1: a failed replacement export retires the earlier download', async ({ page }) => {
  await page.goto('/full.html');
  const source = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  const chooseExport = async () => {
    await source.getByRole('menuitem', { name: 'File', exact: true }).click();
    await page.getByRole('menuitem', { name: 'Export to Excel', exact: true }).click();
  };
  await chooseExport();
  const download = page.getByRole('link', { name: 'Download workbook.xlsx', exact: true });
  await expect(download).toBeVisible();
  const previous = await download.getAttribute('href');
  await page.route('**/api/xlsx/export', (route) =>
    route.fulfill({ status: 503, json: { error: 'Conversion unavailable' } }),
  );
  await chooseExport();
  await expect(source).toContainText('Conversion unavailable');
  await expect(download).toHaveCount(0);
  expect(
    await page.evaluate(
      async (url) =>
        url &&
        fetch(url).then(
          () => true,
          () => false,
        ),
      previous,
    ),
  ).toBe(false);
});

test('SE-LABS-3.1: the simulated lock follows the other reader while switching identities', async ({
  page,
}) => {
  await page.goto('/full.html');
  const source = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await page.getByRole('button', { name: 'Show collaborator lock', exact: true }).click();
  const select = page.getByRole('button', { name: /Acting as/ });
  const peers = source.getByRole('group', { name: 'Active collaborators', exact: true });
  await expect(peers.getByRole('button', { name: /Morgan/ })).toBeVisible();
  await select.click();
  await page.getByRole('option', { name: 'Morgan', exact: true }).click();
  await expect(peers.getByRole('button', { name: /Alex/ })).toBeVisible();
  await select.click();
  await page.getByRole('option', { name: 'Alex', exact: true }).click();
  await expect(peers.getByRole('button', { name: /Morgan/ })).toBeVisible();
  await page.getByRole('button', { name: 'Show collaborator lock', exact: true }).click();
  await expect(peers).toHaveCount(0);
});

test('SE-LABS-3.1: import and export report the HTTP status when an upstream returns plain text', async ({
  page,
}) => {
  await page.goto('/full.html');
  const editor = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  await page.route('**/api/xlsx/*', (route) =>
    route.fulfill({ status: 503, contentType: 'text/plain', body: 'Temporarily unavailable' }),
  );
  await editor.getByRole('menuitem', { name: 'File', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Export to Excel', exact: true }).click();
  await expect(editor).toContainText('Excel export failed (HTTP 503).');
  await editor.getByRole('menuitem', { name: 'File', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Import Excel…', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Import Excel workbook' });
  await dialog.locator('input[type=file]').setInputFiles({
    name: 'sample.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: Buffer.from('fixture'),
  });
  await expect(dialog.getByRole('alert')).toHaveText('Excel import failed (HTTP 503).');
  await expect(dialog.getByRole('button', { name: 'Replace workbook' })).toBeDisabled();
});

test('SE-DOC-2.1, SE-LABS-3.1: a wide table preview stays scrollable inside a mobile page', async ({
  page,
}) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/full.html');
  const source = page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
  const address = source.getByRole('textbox', { name: 'Selected cell or range' });
  await source.locator('td[data-x="0"][data-y="0"]').first().waitFor();
  await address.fill('Z1');
  await address.press('Enter');
  const formula = source.getByRole('textbox', { name: 'Cell value or formula' });
  await formula.fill('Right edge');
  await formula.press('Control+Enter');
  await page.getByRole('button', { name: 'Preview full table' }).click();
  const table = page.getByRole('table', { name: 'Inserted document table' });
  await expect(table.getByRole('cell', { name: 'Right edge' })).toHaveCount(1);
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(390);
  const visible = await table.evaluate((el) => {
    const parent = el.parentElement;
    if (!parent) return false;
    parent.scrollLeft = parent.scrollWidth;
    return (
      parent.scrollLeft > 0 &&
      el.getBoundingClientRect().right <= parent.getBoundingClientRect().right + 1
    );
  });
  expect(visible).toBe(true);
});
