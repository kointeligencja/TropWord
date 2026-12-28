/**
 * Polski / English: the switch works at once, in the middle of work, and changes nothing in the document.
 * Synthetic fixture only.
 */
import { test, expect, type Page } from '@playwright/test';
import fs from 'node:fs';
import path from 'node:path';
import { startHub } from './hub';
import { open } from './window-open';

const choose = async (page: Page, code: 'pl' | 'en') => {
  await page.getByTestId('topbar-more-btn').click();
  await page.getByTestId(`language-${code}`).click();
  await page.keyboard.press('Escape');
};
/** folio also renders headers and notes as editors; this is the main text. */
const body = (page: Page) => page.locator('.ProseMirror[role="textbox"]');
const exportButton = (page: Page, name: string) => page.getByRole('button', { name, exact: true });

test('switching keeps typed text, undo and the original file', async ({ page }) => {
  const hub = await startHub(['recenzja-lo']);
  try {
    await open(page, hub, 'recenzja-lo.docx', 'Termin płatności');
    await expect(exportButton(page, 'Eksportuj dla klienta')).toBeVisible();
    await expect(page.getByText('akapit 8').first()).toBeVisible();

    await page.locator('.layout-page').getByText('Umowę sporządzono').first().click();
    await page.keyboard.press('End');
    await page.keyboard.type(' Dopisek przed zmianą języka.');
    const view = page.getByTestId('folio-view');
    // Switched at once, before the autosave: the editor must stay the same instance.
    await page.evaluate(() => { (document.querySelector('.ProseMirror[role="textbox"]') as HTMLElement & { marker?: number }).marker = 1; });
    await choose(page, 'en');

    await expect(exportButton(page, 'Export for client')).toBeVisible();
    await expect(page.getByText('paragraph 8').first()).toBeVisible();
    await expect(page.locator('html')).toHaveAttribute('lang', 'en');
    expect(await page.evaluate(() => (document.querySelector('.ProseMirror[role="textbox"]') as HTMLElement & { marker?: number }).marker)).toBe(1);
    await expect(body(page)).toContainText('Dopisek przed zmianą języka.');

    await expect(view).toHaveAttribute('data-save-status', 'saved', { timeout: 20_000 });

    // Undo of what was typed before the switch still works after it.
    await page.locator('.layout-page').getByText('Dopisek przed zmianą').first().click();
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+z' : 'Control+z');
    await expect(body(page)).not.toContainText('Dopisek przed zmianą języka.');

    // Remembered after a reload, and back to Polish.
    await expect(view).toHaveAttribute('data-save-status', 'saved', { timeout: 20_000 });
    await page.reload();
    await expect(exportButton(page, 'Export for client')).toBeVisible({ timeout: 30_000 });
    await choose(page, 'pl');
    await expect(exportButton(page, 'Eksportuj dla klienta')).toBeVisible();
    await expect(page.getByText('akapit 8').first()).toBeVisible();
    expect(fs.readFileSync(path.join(hub.workspace, 'recenzja-lo.docx')).equals(
      fs.readFileSync(path.resolve(import.meta.dirname, '../fixtures/edytor/recenzja-lo.docx')))).toBe(true);
  } finally {
    await hub.stop();
  }
});

test.describe('a browser that is not Polish', () => {
  test.use({ locale: 'en-GB' });
  test('starts in English, also with an empty folder, and can be switched there', async ({ page }) => {
    const hub = await startHub([]);
    try {
      await page.goto(hub.launchUrl);
      const screen = page.getByTestId('empty-workspace-screen');
      await expect(screen.getByRole('heading')).toHaveText('The working folder is empty', { timeout: 30_000 });
      await page.getByTestId('language-pl').click();
      await expect(screen.getByRole('heading')).toHaveText('Katalog roboczy jest pusty');
    } finally {
      await hub.stop();
    }
  });
});
