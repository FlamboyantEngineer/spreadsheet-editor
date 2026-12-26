import { expect, type Page, test } from '@playwright/test';
import { isObject } from '../src/model/decoding.js';
import { assertWorkbook, type Workbook } from '../src/model/workbook.js';

const source = (page: Page) =>
  page.getByRole('region', { name: 'Spreadsheet editor', exact: true });
const firstCell = (page: Page) => source(page).locator('td[data-x="0"][data-y="0"]').first();
const proposalCard = (page: Page) =>
  source(page)
    .getByRole('article', { name: 'Suggestion: Edit A1', exact: true })
    .filter({
      has: page.getByRole('button', { name: 'Calculations!A1', exact: true }),
    });

async function actAs(page: Page, name: 'Alex' | 'Morgan') {
  await page.getByRole('button', { name: /Acting as/ }).click();
  await page.getByRole('option', { name, exact: true }).click();
}

async function selectMode(page: Page, name: 'Reviewing' | 'Authoring') {
  await source(page)
    .getByRole('button', { name: /Editing mode$/ })
    .click();
  await page.getByRole('option', { name, exact: true }).click();
}

async function pressGridUndo(page: Page) {
  await firstCell(page).click();
  await page.keyboard.press('Control+z');
}

async function propose(page: Page, text: string) {
  const formula = source(page).getByRole('textbox', { name: 'Cell value or formula', exact: true });
  await formula.fill(text);
  await formula.press('Control+Enter');
}

async function reply(page: Page, text: string) {
  const thread = source(page).getByRole('group', {
    name: 'Comment thread Calculations!A1',
    exact: true,
  });
  await expect(thread).toBeVisible();
  await thread.getByRole('textbox', { name: 'Reply to comment', exact: true }).fill(text);
  await thread.getByRole('button', { name: 'Post reply', exact: true }).click();
  await expect(thread).toContainText(text);
}

/** Read the live insertion payload that the full lab presents to document consumers. */
async function snapshot(page: Page): Promise<Workbook> {
  const preview = page.getByRole('region', { name: 'Document insertion preview', exact: true });
  const payload = preview.locator('details > pre');
  const previous = await payload.allTextContents();
  await preview.getByRole('button', { name: 'Preview live spreadsheet', exact: true }).click();
  if (!(await payload.isVisible()))
    await preview.getByText('Insertion payload', { exact: true }).click();
  if (previous.length) await expect(payload).not.toHaveText(previous[0]);
  const capture: unknown = JSON.parse(await payload.innerText());
  if (!isObject(capture) || !('workbook' in capture))
    throw new Error('The insertion payload carries no workbook.');
  const { workbook } = capture;
  assertWorkbook(workbook);
  return workbook;
}

const proposals = (workbook: Workbook) =>
  (workbook.suggestions ?? []).filter((suggestion) =>
    suggestion.changes.some(
      (change) => change.sheetId === 'calculations' && change.address === 'A1',
    ),
  );

test('SE-REVIEW-2.1, SE-REVIEW-7.1: a cell keeps its first proposal and discussion until the author decides', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto('/full.html');
  const editor = source(page);
  const cell = firstCell(page);
  await expect(cell).toHaveText('Example');
  const permissions = page.getByRole('button', { name: 'Reviewer permissions', exact: true });
  await permissions.click();
  await expect(editor).toHaveAttribute('data-mode', 'review');

  const undo = editor.getByRole('button', { name: 'Undo', exact: true });
  await propose(page, 'Withdrawn before discussion');
  await expect(cell).toHaveText('Withdrawn before discussion');
  await expect(undo).toBeEnabled();
  await pressGridUndo(page);
  await expect(cell).toHaveText('Example');
  await propose(page, 'First proposal');
  await expect(cell).toHaveText('First proposal');
  const before = await snapshot(page);
  const created = proposals(before);
  expect(created).toHaveLength(1);
  const [original] = created;
  expect(original).toMatchObject({
    author: { id: 'alex' },
    status: 'pending',
    changes: [{ before: 'Example', after: 'First proposal' }],
  });
  expect(before.worksheets[0].data[0][0]).toBe('Example');
  await propose(page, 'Original reviewer replacement');
  const first = proposalCard(page);
  await expect(first).toContainText('First proposal');
  await expect(first.getByRole('button', { name: 'Accept suggestion' })).toBeDisabled();
  await reply(page, 'Keep the first wording for review.');

  await actAs(page, 'Morgan');
  await cell.dblclick();
  const native = cell.getByRole('textbox');
  await native.fill('Other reviewer replacement');
  await native.press('Enter');
  await expect(editor.getByRole('textbox', { name: 'Selected cell or range' })).toHaveValue('A1');
  await expect(native).toHaveValue('Other reviewer replacement');
  await expect(native).toBeFocused();
  await native.press('Escape');
  await reply(page, 'I would like to discuss that wording.');
  await actAs(page, 'Alex');
  await expect(undo).toBeDisabled();
  await pressGridUndo(page);
  await expect(cell).toHaveText('First proposal');
  await actAs(page, 'Morgan');
  await permissions.click();
  if ((await editor.getAttribute('data-mode')) !== 'author') await selectMode(page, 'Authoring');
  await expect(cell).toHaveText('Example');
  await first.getByRole('button', { name: 'Accept suggestion', exact: true }).click();
  await expect(cell).toHaveText('First proposal');
  await permissions.click();
  await expect(editor).toHaveAttribute('data-mode', 'review');
  await cell.click();
  await propose(page, 'Next proposal');
  await expect(cell).toHaveText('Next proposal');
  const after = await snapshot(page);
  const [decided, next] = proposals(after);
  expect(proposals(after)).toHaveLength(2);
  expect(decided).toMatchObject({
    id: original.id,
    status: 'accepted',
    decidedBy: { id: 'morgan' },
    commentThreadId: original.commentThreadId,
    author: original.author,
    changes: original.changes,
  });
  expect(next).toMatchObject({
    author: { id: 'morgan' },
    status: 'pending',
    changes: [{ before: 'First proposal', after: 'Next proposal' }],
  });
  expect(next.commentThreadId).not.toBe(original.commentThreadId);
  const threads = after.comments?.filter(
    (thread) => thread.sheetId === 'calculations' && thread.range === 'A1' && thread.suggestion,
  );
  expect(threads).toHaveLength(2);
  expect(threads?.find((thread) => thread.id === original.commentThreadId)).toMatchObject({
    state: 'resolved',
    decision: { decision: 'accept', by: 'morgan', suggestion: original.id },
    entries: [
      expect.anything(),
      { author: 'alex', text: 'Keep the first wording for review.' },
      { author: 'morgan', text: 'I would like to discuss that wording.' },
    ],
  });
  expect(after.comments?.find((thread) => thread.id === next.commentThreadId)).toMatchObject({
    state: 'open',
    suggestion: next.id,
  });
  expect(after.worksheets[0].data[0][0]).toBe('First proposal');
  expect(errors).toEqual([]);
});

test('SE-REVIEW-2.1: a decision protects the proposal from reviewer withdrawal even without replies', async ({
  page,
}) => {
  await page.goto('/full.html');
  const editor = source(page);
  const cell = firstCell(page);
  await expect(cell).toHaveText('Example');
  await selectMode(page, 'Reviewing');
  await propose(page, 'Decided without replies');
  await expect(cell).toHaveText('Decided without replies');
  await actAs(page, 'Morgan');
  const undo = editor.getByRole('button', { name: 'Undo', exact: true });
  await expect(undo).toBeDisabled();
  await pressGridUndo(page);
  await selectMode(page, 'Authoring');
  await proposalCard(page).getByRole('button', { name: 'Reject suggestion', exact: true }).click();
  await actAs(page, 'Alex');
  await selectMode(page, 'Reviewing');
  await expect(undo).toBeDisabled();
  await pressGridUndo(page);
  const after = await snapshot(page);
  expect(proposals(after)).toMatchObject([
    {
      status: 'rejected',
      decidedBy: { id: 'morgan' },
      changes: [{ after: 'Decided without replies' }],
    },
  ]);
  const thread = after.comments?.find((item) => item.suggestion === proposals(after)[0].id);
  expect(thread?.entries).toHaveLength(1);
  expect(thread?.decision).toMatchObject({ decision: 'reject', by: 'morgan' });
  expect(after.worksheets[0].data[0][0]).toBe('Example');
});
