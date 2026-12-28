import { test, expect } from '@playwright/test';
import { startHub } from './hub';

test('the error screen names why the address did not sign in, and a fresh address pasted over it works', async ({ browser }) => {
  const hub = await startHub([]);
  try {
    const page = async () => (await browser.newContext({ locale: 'pl-PL' })).newPage();
    const first = await page();
    await first.goto(hub.launchUrl);
    await expect(first.getByTestId('empty-workspace-screen')).toBeVisible();
    await expect(first.getByTestId('empty-next-step')).toContainText('Następny krok');

    const second = await page();
    await second.goto(hub.launchUrl);
    await expect(second.getByText('został już raz użyty')).toBeVisible();

    const bare = await page();
    await bare.goto(`${hub.origin}/`);
    await expect(bare.getByText('nie zawiera jednorazowego klucza')).toBeVisible();
    await bare.goto(`${hub.origin}/#token=`);
    await expect(bare.getByText('pusty albo niepełny')).toBeVisible();

    const launch = await fetch(`${hub.origin}/api/auth/launch`, { method: 'POST', headers: { 'X-LexDocx-Token': 'c'.repeat(64) } });
    await bare.goto(((await launch.json()) as { url: string }).url);
    await expect(bare.getByTestId('empty-workspace-screen')).toBeVisible();
    expect(bare.url()).not.toContain('token=');
  } finally {
    await hub.stop();
  }
});
