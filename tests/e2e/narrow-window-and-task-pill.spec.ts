/**
 * User walkthrough 2026-12-24: the window next to the chat (narrow), and assigning a task from selected text.
 * Synthetic fixture only.
 */
import { test, expect, type Page } from '@playwright/test';
import { startHub } from './hub';
import { open } from './window-open';

/** Top bar buttons whose centre is hidden by another element, or that stick out of the window. */
const unreachableButtons = (page: Page) => page.evaluate(() =>
  Array.from(document.querySelectorAll<HTMLElement>('header button')).flatMap((button) => {
    const rect = button.getBoundingClientRect();
    if (rect.width === 0) return [];
    const points = [rect.left + 3, rect.left + rect.width / 2, rect.right - 3];
    const reachable = points.every((x) => button.contains(document.elementFromPoint(x, rect.top + rect.height / 2)));
    return reachable ? [] : [button.getAttribute('aria-label') ?? button.textContent ?? '?'];
  }));

const pageOverflow = (page: Page) => page.evaluate(() => {
  const sheet = document.querySelector('.layout-page')!.getBoundingClientRect();
  return Math.max(0, Math.round(sheet.right - document.documentElement.clientWidth), Math.round(-sheet.left));
});

for (const mode of ['review', 'draft'] as const) {
  test(`every top bar button stays reachable and the page fits from 1024 to 420 px (${mode})`, async ({ page }) => {
    const hub = await startHub(['umowa-lo']);
    try {
      await open(page, hub, 'umowa-lo.docx', 'UMOWA');
      if (mode === 'draft') {
        await page.getByTestId('work-mode-pill').click();
        await page.getByRole('menuitemradio', { name: /Własny projekt/ }).click();
        await expect(page.getByTestId('work-mode-pill')).toContainText('Własny projekt');
      }
      for (const width of [1024, 900, 830, 800, 799, 768, 767, 700, 640, 639, 560, 480, 420]) {
        await page.setViewportSize({ width, height: 900 });
        await expect.poll(() => unreachableButtons(page), { message: `${width} px` }).toEqual([]);
        await expect.poll(() => pageOverflow(page), { message: `${width} px` }).toBe(0);
        await expect(page.getByRole('button', { name: 'Eksportuj dla klienta' }).first()).toBeVisible();
      }

      // What left the bar is in the "•••" menu, and works there.
      await page.getByTestId('topbar-more-btn').click();
      await page.getByTestId('menu-toggle-outline').click();
      await expect(page.getByTestId('menu-toggle-outline')).toHaveCount(0);
      await page.getByTestId('topbar-more-btn').click();
      await expect(page.getByTestId('menu-toggle-outline')).toHaveAttribute('aria-checked', 'true');
      await expect(page.getByTestId('menu-toggle-formatting')).toBeVisible();
      await page.getByTestId('menu-compare').click();
      await expect(page.getByRole('dialog', { name: /Porównaj wersje/ })).toBeVisible();
    } finally {
      await hub.stop();
    }
  });
}

test('the task button comes back after scrolling while the text is still selected', async ({ page }) => {
  const hub = await startHub(['p3000-lo']);
  try {
    await open(page, hub, 'p3000-lo.docx', 'Ustęp 2.');
    const pill = page.getByTestId('selection-task-pill');
    const text = page.locator('.layout-page').getByText('Ustęp 2.').first();
    await text.dblclick();
    await expect(pill).toBeVisible();

    await page.mouse.wheel(0, 40);
    await expect.poll(async () => {
      const [button, selected] = [await pill.boundingBox(), await text.boundingBox()];
      return button && selected ? Math.abs(button.y - selected.y) < 90 : false;
    }).toBe(true);

    // Out of sight: no button. Back in sight: the button again.
    await page.mouse.wheel(0, 2500);
    await page.waitForTimeout(500);
    await expect(pill).toHaveCount(0);
    await page.mouse.wheel(0, -2500);
    await expect(pill).toBeVisible();

    // Used once, it does not come back by itself.
    await page.getByTestId('selection-pill-copy').click();
    await expect(pill).toHaveCount(0);
    await page.mouse.wheel(0, 40);
    await page.waitForTimeout(500);
    await expect(pill).toHaveCount(0);
  } finally {
    await hub.stop();
  }
});

test('what is typed right after "Zleć Asystentowi" goes to the task, never to the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await open(page, hub, 'umowa-lo.docx', 'UMOWA');
    const words = ['usunięcia wad', 'przekazania dok', 'wykonania dzie'];
    for (const [index, word] of words.entries()) {
      if (index === 1) await page.getByTestId('lawyer-tasks-toggle').click();
      if (index === 2) await page.getByRole('button', { name: 'Zwiń panel boczny' }).click();
      await page.locator('.layout-page').getByText(word).first().dblclick();
      await expect(page.getByTestId('selection-pill-assign')).toBeVisible();
      // The next task of the event loop: earlier than any key a person can press.
      const focused = await page.getByTestId('selection-pill-assign').evaluate(async (button: HTMLElement) => {
        button.click();
        await new Promise((resolve) => {
          const channel = new MessageChannel();
          channel.port1.onmessage = resolve;
          channel.port2.postMessage(0);
        });
        return (document.activeElement as HTMLElement | null)?.dataset.testid;
      });
      expect(focused, word).toBe('task-composer-textarea');
      await page.keyboard.type(`Zadanie ${index}`);
      await expect(page.getByTestId('task-composer-textarea')).toHaveValue(`Zadanie ${index}`);
      await page.getByTestId('task-composer-submit').click();
      await expect(page.getByTestId('task-card')).toHaveCount(index + 1);
    }
    await expect(page.locator('.ProseMirror[role="textbox"]')).not.toContainText('Zadanie');
  } finally {
    await hub.stop();
  }
});
