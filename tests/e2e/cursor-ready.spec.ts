/**
 * Owner rule 2026-12-24: every action leaves the cursor where the user needs it next. Real clicks and keys only.
 * Synthetic fixtures only.
 */
import fs from 'node:fs';
import path from 'node:path';
import { test, expect, type Page } from '@playwright/test';
import { mcp, startHub } from './hub';
import { open } from './window-open';

const mod = process.platform === 'darwin' ? 'Meta' : 'Control';
const contract = (page: Page) => page.locator('.ProseMirror[role="textbox"]');
const composer = (page: Page) => page.getByTestId('task-composer-textarea');
const cursorInContract = (page: Page) => page.evaluate(() => Boolean(document.activeElement?.closest('.ProseMirror')));
const word = (page: Page, text: string) => page.locator('.layout-page').getByText(text).first();

async function assign(page: Page, text: string): Promise<void> {
  await word(page, text).dblclick();
  await page.getByTestId('selection-pill-assign').click();
}

async function command(page: Page, name: string): Promise<void> {
  await page.keyboard.press(`${mod}+k`);
  await page.getByTestId('command-palette-input').fill(name);
  await page.keyboard.press('Enter');
}

test('a window opened from the command palette takes the keyboard: nothing reaches the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    await word(page, 'usunięcia wad').click();
    const before = await contract(page).innerText();
    for (const [name, title] of [
      ['nowy dokument', /Nowy dokument/], ['zmień lub wgraj', /Dokumenty w katalogu/], ['porównaj', /Porównaj wersje/],
      ['eksportuj', /Eksportuj dla klienta/], ['połącz', /asystent/i], ['skróty', /Skróty/],
    ] as const) {
      await command(page, name);
      await page.keyboard.type('xq'); // at once, also while the window is still loading
      const dialog = page.getByRole('dialog', { name: title });
      await expect(dialog).toBeVisible();
      await expect.poll(() => dialog.evaluate((el) => el.contains(document.activeElement)), { message: name }).toBe(true);
      await page.keyboard.type('xq');
      expect(await contract(page).innerText(), name).toBe(before);
      await page.keyboard.press('Escape');
      await expect(dialog).toHaveCount(0);
      await expect.poll(() => cursorInContract(page), { message: `${name}: back in the contract` }).toBe(true);
    }
    // A command that opens a field, not a window.
    await word(page, 'usunięcia wad').dblclick();
    await command(page, 'zleć');
    await expect(composer(page)).toBeFocused();
  } finally {
    await hub.stop();
  }
});

test('new document: type the name, Enter, and write; the list finds a file by a part of its name', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    fs.copyFileSync(path.join(hub.workspace, 'umowa-lo.docx'), path.join(hub.workspace, 'Żółta umowa.docx'));
    await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    const fileButton = page.locator('header button').filter({ hasText: '.docx' }).first();
    await fileButton.click();
    await page.getByTestId('doc-picker-new-doc').click();
    await expect(page.getByTestId('new-doc-filename-input')).toBeFocused();
    await page.keyboard.type('Moja nowa');
    await expect(page.getByTestId('new-doc-filename-input')).toHaveValue('Moja nowa.docx');
    await page.keyboard.press('Enter');
    await expect(fileButton).toContainText('Moja nowa.docx');
    await expect.poll(() => cursorInContract(page)).toBe(true);
    await page.keyboard.type('Od razu ');
    await expect(contract(page)).toContainText('Od razu ');

    await fileButton.click();
    await expect(page.getByTestId('doc-picker-search')).toBeFocused();
    await page.keyboard.press('Enter'); // nothing typed or chosen: nothing opens
    await page.keyboard.type('brak takiego');
    await expect(page.getByRole('status').filter({ hasText: 'Brak dokumentu' })).toBeVisible();
    await page.keyboard.press(`${mod}+a`);
    await page.keyboard.type('zolta');
    await page.keyboard.press('Enter');
    await expect(fileButton).toContainText('Żółta umowa.docx');
    await expect.poll(() => cursorInContract(page)).toBe(true);
  } finally {
    await hub.stop();
  }
});

test('a document with changes to review opens ready for J/K/A/R, not for typing', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    fs.copyFileSync(path.resolve('tests/fixtures/edytor/recenzja-lo.docx'), path.join(hub.workspace, 'recenzja-lo.docx'));
    await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    // The list of files answers late: a name typed right after the click still goes to the search field.
    await page.reload();
    await expect(contract(page)).toContainText('UMOWA');
    await page.route('**/api/workspace/files*', async (route) => {
      await new Promise((resolve) => setTimeout(resolve, 1500));
      await route.continue();
    });
    const fileButton = page.locator('header button').filter({ hasText: '.docx' }).first();
    await fileButton.click();
    await page.keyboard.type('recenzja');
    expect(await page.getByTestId('doc-picker-search').inputValue()).toBe('recenzja');
    await page.keyboard.press('Enter');
    await expect(fileButton).toContainText('recenzja-lo.docx');
    await expect(page.getByRole('dialog')).toHaveCount(0);
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-save-status', 'saved');
    await page.waitForTimeout(500);
    expect(await cursorInContract(page)).toBe(false);
    const before = await contract(page).innerText();
    await page.keyboard.press('j');
    await expect(page.locator('[data-change-id]').getByText('Odrzuć').first()).toBeVisible();
    expect(await contract(page).innerText()).toBe(before);
  } finally {
    await hub.stop();
  }
});

test('closing Find with Esc returns the cursor to the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    await word(page, 'usunięcia wad').click();
    await page.keyboard.press(`${mod}+f`);
    const dialog = page.getByTestId('find-replace-dialog');
    await expect(dialog).toBeVisible();
    // Folio focuses its search field a moment after the dialog appears; keys pressed before that would go elsewhere.
    await expect(dialog.locator('input').first()).toBeFocused();
    await page.keyboard.type('umowa');
    await page.keyboard.press('Escape');
    await expect(dialog).toHaveCount(0);
    await expect.poll(() => cursorInContract(page)).toBe(true);
  } finally {
    await hub.stop();
  }
});

test('sending a new comment in the margin returns the cursor to the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    await word(page, 'usunięcia wad').dblclick();
    const addComment = page.locator('button[aria-label="Add comment"]');
    await expect(addComment).toBeVisible();
    await addComment.click();
    const input = page.getByPlaceholder('Dodaj komentarz...');
    await expect(input).toBeFocused();
    await input.fill('Uwaga testowa do akapitu.');
    await input.press('Enter');
    await expect(page.locator('.docx-comments-sidebar').getByText('Uwaga testowa do akapitu.')).toBeVisible();
    await expect.poll(() => cursorInContract(page)).toBe(true);
  } finally {
    await hub.stop();
  }
});

test('an unfinished task survives another passage, tab, panel and document; the cursor returns to the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    fs.copyFileSync(path.resolve('tests/fixtures/edytor/fx5-lo.docx'), path.join(hub.workspace, 'fx5-lo.docx'));
    const docId = await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    await assign(page, 'usunięcia wad');
    await page.keyboard.type('Dopisz karę');
    await assign(page, 'przekazania dok');
    await expect(composer(page)).toHaveValue('Dopisz karę');
    await expect(composer(page)).toBeFocused();
    await page.keyboard.type(' umowną');

    await page.getByRole('tab', { name: /Kontrola|Audyt/ }).click();
    await expect(composer(page)).toHaveCount(0);
    await page.getByRole('tab', { name: /Zmiany/ }).click();
    await expect(composer(page)).toHaveValue('Dopisz karę umowną');

    // The Assistant opens another document in the middle of it.
    const other = await mcp<{ docId: string }>(hub, 'open_document', { filePath: 'fx5-lo.docx' });
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-doc-id', other.docId);
    await expect(composer(page)).toHaveCount(0);
    await mcp(hub, 'open_document', { filePath: 'umowa-lo.docx' });
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-doc-id', docId);
    await expect(composer(page)).toHaveValue('Dopisz karę umowną');

    const before = await contract(page).innerText();
    await word(page, 'wykonania dzie').dblclick();
    await page.getByTestId('selection-pill-assign').click();
    await page.keyboard.press(`${mod}+Enter`);
    await expect(page.getByTestId('task-card')).toHaveCount(1);
    await expect.poll(() => cursorInContract(page)).toBe(true);
    // The caret is after the passage: typing adds, it never replaces the selected text.
    await page.keyboard.type('Z');
    await expect.poll(async () => (await contract(page).innerText()).length).toBe(before.length + 1);

    await page.getByTestId('task-edit-btn').click();
    await expect(page.getByTestId('task-edit-textarea')).toBeFocused();
    await page.keyboard.type(' 5%');
    await page.keyboard.press(`${mod}+Enter`);
    await expect(page.getByTestId('task-card')).toContainText('Dopisz karę umowną 5%');
    await expect.poll(() => cursorInContract(page)).toBe(true);
  } finally {
    await hub.stop();
  }
});
