import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { writeWorkbook } from '../src/core/xlsx.ts';

test('sheet tabs support arrow navigation and preserve focus after filter changes', async ({ page }) => {
  await loadDemo(page);
  await expect(page.locator('#workspace h1')).toBeFocused();
  const tabs = page.getByRole('tablist', { name: 'Sheets' });
  await tabs.getByRole('tab', { selected: true }).press('End');
  await expect(tabs.getByRole('tab').last()).toBeFocused();
  await expect(tabs.getByRole('tab').last()).toHaveAttribute('aria-selected', 'true');
  await tabs.getByRole('tab').last().press('Home');
  await expect(tabs.getByRole('tab').first()).toBeFocused();
  await expect(page.getByRole('tabpanel')).toHaveAttribute('aria-labelledby', 'sheet-tab-0');
  await page.locator('#filter-high').press('Enter');
  await expect(page.locator('#filter-high')).toBeFocused();
  await page.locator('#show-info').press('Space');
  await expect(page.locator('#show-info')).toBeFocused();
  await page.getByRole('button', { name: 'New comparison', exact: true }).press('Enter');
  await expect(page.locator('#demo-button')).toBeFocused();
});

async function loadDemo(page: Page) {
  await page.goto('/');
  await page.getByRole('button', { name: 'Review the demo budget' }).click();
  await expect(page.locator('.verdict-bar')).toBeVisible();
}

const count = (page: Page, label: string) => page.locator('.count', { hasText: label }).locator('strong');

test('demo: verdict, counts and the first critical change', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await loadDemo(page);
  await expect(page.locator('html')).toHaveAttribute('lang', 'en');
  await expect(page.locator('.verdict-bar h1')).toHaveText('Risky edit');
  await expect(count(page, 'Critical')).toHaveText('3');
  await expect(count(page, 'High')).toHaveText('3');
  await expect(count(page, 'Medium')).toHaveText('3');
  await expect(page.getByRole('tab', { name: /Revenue/ })).toHaveAttribute('aria-selected', 'true');
  await expect(page.locator('.inspector h2')).toHaveText('Range no longer covers all rows');
  await expect(page.locator('.inspector')).toContainText('=SUM(D2:D4)');
  await expect(page.locator('.inspector')).toContainText('=SUM(D2:D3)');
  await expect(page.locator('.grid td.selected')).toHaveText('44,100');
  await expect(page.getByRole('tab', { name: /Assumptions/ })).toContainText('hidden');
  expect(errors).toEqual([]);
});

test('jumping from the list to a cell on another sheet', async ({ page }) => {
  await loadDemo(page);
  await page.locator('.change', { hasText: 'Formula replaced by its own result' }).click();
  await expect(page.getByRole('tab', { name: /Summary/ })).toHaveAttribute('aria-selected', 'true');
  await expect(page.locator('.inspector .where')).toHaveText('Summary!B3');
  await expect(page.locator('.inspector')).toContainText('=B1-B2');
  await expect(page.locator('.inspector')).toContainText('(constant)');
  await expect(page.locator('.grid td.selected')).toHaveText('167,400');

  await page
    .locator('.change', { hasText: 'Range no longer covers all rows' })
    .filter({ hasText: 'Costs' })
    .click();
  await expect(page.locator('.inspector .where')).toHaveText('Costs!B7 (was B6)');
  await expect(page.locator('.inspector .notes')).toContainText('B2:B6 became B2:B5');
  await expect(page.locator('.inspector .expected code')).toHaveText('=SUM(B2:B6)');
  await expect(page.locator('.inspector .state-label').first()).toHaveText('Before · B6');
  await expect(page.locator('.grid tr.hidden-row')).toHaveCount(1);
});

test('severity filters and recalculated results', async ({ page }) => {
  await loadDemo(page);
  const items = page.locator('.changes li');
  await expect(items).toHaveCount(9);
  await page.locator('.count', { hasText: 'Critical' }).click();
  await expect(items).toHaveCount(3);
  await expect(page.locator('.findings h3')).toHaveText('Critical changes');
  await page.locator('.count', { hasText: 'Critical' }).click();
  await expect(items).toHaveCount(9);
  await page.getByLabel('Show recalculated results').check();
  await expect(items).toHaveCount(18);
  await expect(page.locator('.change.sev-info').first()).toBeVisible();
});

test('real files through the file inputs, and unsupported files', async ({ page }) => {
  await page.goto('/');
  await page.locator('#file-original').setInputFiles({
    name: 'budget.xls',
    mimeType: 'application/vnd.ms-excel',
    buffer: Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]),
  });
  await expect(page.locator('#intro-error')).toContainText('legacy .xls');
  await page.locator('#file-original').setInputFiles({
    name: 'q3-budget.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await readFile('examples/q3-budget.xlsx'),
  });
  await expect(page.locator('#intro-error')).toBeHidden();
  await expect(page.locator('#name-original')).toContainText('4 sheets');
  await page.locator('#file-edited').setInputFiles({
    name: 'q3-budget-ai-edit.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await readFile('examples/q3-budget-ai-edit.xlsx'),
  });
  await expect(page.locator('.verdict-bar h1')).toHaveText('Risky edit');
  await expect(page.locator('.verdict-bar .eyebrow')).toHaveText('q3-budget.xlsx → q3-budget-ai-edit.xlsx');
  await page.getByRole('button', { name: 'New comparison' }).click();
  await expect(page.locator('#intro')).toBeVisible();
});

test('identical workbooks are clean', async ({ page }) => {
  await page.goto('/');
  const file = {
    name: 'q3-budget.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await readFile('examples/q3-budget.xlsx'),
  };
  await page.locator('#file-original').setInputFiles(file);
  await page.locator('#file-edited').setInputFiles(file);
  await expect(page.locator('.verdict-bar h1')).toHaveText('No meaningful changes');
  await expect(page.locator('.findings')).toContainText('No changes in this view.');
});

test('an openpyxl resave without formula caches compares cleanly', async ({ page }) => {
  await page.goto('/');
  await page.locator('#file-original').setInputFiles('examples/q3-budget.xlsx');
  await page.locator('#file-edited').setInputFiles('tests/fixtures/q3-budget-openpyxl.xlsx');
  await expect(page.locator('.verdict-bar h1')).toHaveText('No meaningful changes');
  await expect(page.locator('#intro-error')).toBeHidden();
});

test('inserted last budget row is included in the total', async ({ page }) => {
  const make = (withNewRow: boolean, formula: string) => {
    const cells: Parameters<typeof writeWorkbook>[0][number]['cells'] = {
      A1: 'Item',
      B1: 'Amount',
      A2: 'Rent',
      B2: 100,
      A3: 'Cloud',
      B3: 60,
    };
    if (withNewRow) {
      cells.A4 = 'Insurance';
      cells.B4 = 20;
    }
    const total = withNewRow ? 5 : 4;
    cells[`A${total}`] = 'Total';
    cells[`B${total}`] = { f: formula, v: withNewRow ? 180 : 160 };
    return Buffer.from(writeWorkbook([{ name: 'Budget', cells }]));
  };
  await page.goto('/');
  await page.locator('#file-original').setInputFiles({
    name: 'before.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: make(false, 'SUM(B2:B3)'),
  });
  await page.locator('#file-edited').setInputFiles({
    name: 'after.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: make(true, 'SUM(B2:B4)'),
  });
  await expect(page.locator('.verdict-bar h1')).toHaveText('No meaningful changes');
  await page.getByRole('button', { name: 'New comparison' }).click();
  await page.locator('#file-original').setInputFiles({
    name: 'before.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: make(false, 'SUM(B2:B3)'),
  });
  await page.locator('#file-edited').setInputFiles({
    name: 'after.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: make(true, 'SUM(B2:B3)'),
  });
  await expect(page.locator('.verdict-bar h1')).toHaveText('Risky edit');
  await expect(page.locator('.inspector h2')).toHaveText('Range no longer covers all rows');
});

test('a failed replacement clears its slot rather than comparing stale input', async ({ page }) => {
  await loadDemo(page);
  await page.locator('#file-original').setInputFiles({
    name: 'broken.xlsx',
    mimeType: 'application/octet-stream',
    buffer: Buffer.from('broken'),
  });
  await expect(page.locator('#intro-error')).toBeVisible();
  await expect(page.locator('#slot-original')).not.toHaveClass(/filled/);
  await page.locator('#file-edited').setInputFiles({
    name: 'new-edited.xlsx',
    mimeType: 'application/octet-stream',
    buffer: await readFile('examples/q3-budget.xlsx'),
  });
  await expect(page.locator('#intro')).toBeVisible();
  await expect(page.locator('#workspace')).toBeHidden();
});

test('a pending file read cannot replace a newer demo or comparison', async ({ page }) => {
  await page.addInitScript(() => {
    const read = File.prototype.arrayBuffer;
    File.prototype.arrayBuffer = async function () {
      if (this.name === 'slow.xlsx') await new Promise((resolve) => setTimeout(resolve, 600));
      return read.call(this);
    };
  });
  await page.goto('/');
  await page.locator('#file-original').setInputFiles({
    name: 'slow.xlsx',
    mimeType: 'application/octet-stream',
    buffer: await readFile('examples/q3-budget.xlsx'),
  });
  await page.getByRole('button', { name: 'Review the demo budget' }).click();
  await page.waitForTimeout(800);
  await expect(page.locator('.verdict-bar .eyebrow')).toHaveText('q3-budget.xlsx → q3-budget-ai-edit.xlsx');
  await expect(page.locator('.verdict-bar h1')).toHaveText('Risky edit');
});

test('workbook markup is rendered as text and never interpreted', async ({ page }) => {
  await loadDemo(page);
  // Names are also untrusted workbook data; a hostile filename must stay a text node.
  await page.locator('#file-edited').setInputFiles({
    name: '<img src=x onerror=alert(1)>.xlsx',
    mimeType: 'application/octet-stream',
    buffer: await readFile('examples/q3-budget-ai-edit.xlsx'),
  });
  await expect(page.locator('.verdict-bar .eyebrow')).toContainText('<img src=x onerror=alert(1)>.xlsx');
  await expect(page.locator('.verdict-bar img')).toHaveCount(0);
});

test('exports and the demo files are generated in the tab', async ({ page }) => {
  await loadDemo(page);
  const [md] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: 'Review summary (Markdown)' }).click(),
  ]);
  expect(md.suggestedFilename()).toBe('sheet-sentry-review.md');
  const markdown = await readFile((await md.path())!, 'utf8');
  expect(markdown).toContain('# Sheet Sentry review');
  expect(markdown).toContain('**Verdict:** Risky');

  const [csv] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: 'All changes (CSV)' }).click(),
  ]);
  const text = await readFile((await csv.path())!, 'utf8');
  expect(text.split('\n')[0]).toBe('severity,kind,sheet,cell,original_cell,before,after,detail');
  // Formulas in the CSV are neutralized so a spreadsheet app shows them as text.
  expect(text).toContain("'=SUM(");

  const [json] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: 'Full report (JSON)' }).click(),
  ]);
  const report = JSON.parse(await readFile((await json.path())!, 'utf8'));
  expect(report.verdict).toBe('risky');
  expect(report.tool.name).toBe('Sheet Sentry');

  await page.getByRole('button', { name: 'New comparison' }).click();
  const [first] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: 'Download the demo files' }).click(),
  ]);
  expect(first.suggestedFilename()).toBe('q3-budget.xlsx');
  const bytes = await readFile((await first.path())!);
  expect(bytes.subarray(0, 2).toString()).toBe('PK');
});

test('no network requests leave the page origin', async ({ page, baseURL }) => {
  const origin = new URL(baseURL!).origin;
  const outside: string[] = [];
  // Local security software (for example Kaspersky web protection) injects its own script into pages
  // served over plain HTTP. Those requests are not made by Sheet Sentry, so they are ignored here.
  const injected = /\.kaspersky-labs\.com\//;
  page.on('request', (request) => {
    const url = request.url();
    if (injected.test(url)) return;
    if (!url.startsWith(origin) && !url.startsWith('blob:') && !url.startsWith('data:')) outside.push(url);
  });
  await loadDemo(page);
  await page.locator('.change').nth(2).click();
  expect(outside).toEqual([]);
});

test('phone layout has no horizontal scroll', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await loadDemo(page);
  const overflow = await page.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
  expect(overflow).toBeLessThanOrEqual(0);
  await expect(page.locator('.inspector')).toBeVisible();
});

test('the Turkish page reviews the Turkish budget with the same findings', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto('/');
  await page.getByRole('link', { name: 'Türkçe' }).click();
  await expect(page).toHaveURL(/\/tr\/$/);
  await expect(page.locator('html')).toHaveAttribute('lang', 'tr');
  await page.getByRole('button', { name: 'Örnek bütçeyi inceleyin' }).click();
  await expect(page.locator('.verdict-bar h1')).toHaveText('Riskli düzenleme');
  await expect(count(page, 'Kritik')).toHaveText('3');
  await expect(count(page, 'Yüksek')).toHaveText('3');
  await expect(count(page, 'Orta')).toHaveText('3');
  await expect(page.locator('.grid td.selected')).toHaveText('44.100');
  await page.locator('.change', { hasText: 'Formülün yerine kendi sonucu yazılmış' }).click();
  await expect(page.locator('.inspector .where')).toHaveText('Özet!B3');
  await expect(page.locator('.grid td.selected')).toHaveText('167.400');
  await expect(page.locator('#workspace')).not.toContainText(/\b(the|was|changed|formula|cells)\b/i);
  await page.setViewportSize({ width: 320, height: 800 });
  expect(await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 1)).toBe(false);
  expect(errors).toEqual([]);
});
