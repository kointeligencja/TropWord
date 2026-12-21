/**
 * R-UX2 browser e2e tests (synthetic fixtures only) reproducing all 6 discrepancies:
 * 1. J/K focus bug: pressing J from initial body focus must not leave focus in .ProseMirror; subsequent k? must navigate & open shortcuts help without typing into document.
 * 2. ExportClientModal overwrite checkbox flow for .klient.docx and .final.docx on output_exists (409).
 * 3. „Własny projekt” (draft) mode must not create tracked changes when typing; „Recenzja umowy” stays suggesting.
 * 4. „Przywróć oryginał” refreshes the Folio view immediately.
 * 5. Footnote/header/footer change cards in folio mode are non-actionable with Word-only explanation, excluded from bulk Assistant count, and refusals show as error notices.
 * 6. McpConnectModal configuration snippets use `node <ścieżka-do-TropWord>/bin/lex-docx-mcp.mjs`, not `npx lex-docx-mcp`.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

async function openAndWait(page: Page, launchUrl: string) {
  await page.goto(launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });
}

async function caretAtEnd(page: Page, text: string): Promise<string | null> {
  return page.evaluate((needle) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) =>
      (el.textContent ?? '').includes(needle),
    );
    if (!p) return null;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    if (!last) return null;
    const range = document.createRange();
    range.setStart(last, last.length);
    range.collapse(true);
    const selection = window.getSelection()!;
    selection.removeAllRanges();
    selection.addRange(range);
    return p.getAttribute('data-para-id');
  }, text);
}

test('R-UX2 #1: J/K from initial body focus must not steal focus to .ProseMirror or type k? into the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' });
    const docId = opened.docId;
    const snap = await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });

    for (const [needle, oldText, newText, reason] of [
      ['14 dni', '14 dni', '21 dni', 'Zmiana 1'],
      ['dwóch', 'dwóch', 'trzech', 'Zmiana 2'],
    ] as const) {
      const anchor = snap.anchors.find((a) => a.visibleText.includes(needle));
      expect(anchor).toBeTruthy();
      const res = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', {
        docId,
        anchorId: anchor!.anchorId,
        oldText,
        newText,
        reason,
      });
      expect(res.status, res.reason).toBe('applied');
    }

    await openAndWait(page, hub.launchUrl);
    await expect(page.locator('[data-change-id]')).toHaveCount(2, { timeout: 15_000 });
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 2');

    // Explicitly verify initial focus is document.body (outside .ProseMirror and outside any panel button)
    const activeTagBefore = await page.evaluate(() => document.activeElement?.tagName);
    expect(activeTagBefore).toBe('BODY');

    // Press J to navigate to change 2, then wait for paraIdMap + scrollToParaId rAFs to finish
    await page.keyboard.press('j');
    await expect(page.getByTestId('active-change-counter')).toHaveText('2 / 2');
    await page.waitForTimeout(400);

    // Focus must NOT remain inside .ProseMirror
    const inProseMirror = await page.evaluate(() => Boolean(document.activeElement?.closest?.('.ProseMirror')));
    expect(inProseMirror).toBe(false);

    // Typing k? must execute shortcuts (K -> 1 / 2, ? -> opens help modal), NEVER type into the document
    await page.keyboard.type('k?');
    await expect(page.getByTestId('active-change-counter')).toHaveText('1 / 2');
    await expect(page.getByTestId('shortcuts-help-modal')).toBeVisible();

    const pmText = await page.evaluate(() =>
      [...document.querySelectorAll('.ProseMirror')].map((el) => el.textContent ?? '').join('\n'),
    );
    expect(pmText).not.toContain('k?');
  } finally {
    await hub.stop();
  }
});

test('R-UX2 #2: ExportClientModal offers overwrite checkbox for existing .klient.docx and .final.docx', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    // Pre-create derived files outside this hub session to trigger output_exists (409)
    const src = path.join(hub.workspace, 'umowa-lo.docx');
    fs.copyFileSync(src, path.join(hub.workspace, 'umowa-lo.klient.docx'));
    fs.copyFileSync(src, path.join(hub.workspace, 'umowa-lo.final.docx'));

    await openAndWait(page, hub.launchUrl);
    await page.getByRole('button', { name: 'Eksportuj dla klienta' }).click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();

    // 1) .klient.docx (redline mode is default)
    const submitKlient = dialog.getByRole('button', { name: 'Generuj .klient.docx' });
    await expect(submitKlient).toBeEnabled({ timeout: 15_000 });
    await submitKlient.click();

    const klientCheckbox = dialog.getByRole('checkbox', { name: /Nadpisz istniejący plik umowa-lo\.klient\.docx/ });
    await expect(klientCheckbox).toBeVisible({ timeout: 10_000 });
    await expect(submitKlient).toBeDisabled();
    await klientCheckbox.check();
    await expect(submitKlient).toBeEnabled();
    await submitKlient.click();
    await expect(dialog.getByRole('link', { name: /Pobierz umowa-lo\.klient\.docx/ })).toBeVisible({ timeout: 15_000 });

    // 2) .final.docx (clean mode)
    await dialog.getByRole('radio', { name: /Wersja czysta/ }).check();
    const submitFinal = dialog.getByRole('button', { name: 'Generuj .final.docx' });
    await expect(submitFinal).toBeEnabled({ timeout: 15_000 });
    await submitFinal.click();

    const finalCheckbox = dialog.getByRole('checkbox', { name: /Nadpisz istniejący plik umowa-lo\.final\.docx/ });
    await expect(finalCheckbox).toBeVisible({ timeout: 10_000 });
    await expect(submitFinal).toBeDisabled();
    await finalCheckbox.check();
    await expect(submitFinal).toBeEnabled();
    await submitFinal.click();
    await expect(dialog.getByRole('link', { name: /Pobierz umowa-lo\.final\.docx/ })).toBeVisible({ timeout: 15_000 });
  } finally {
    await hub.stop();
  }
});

test('R-UX2 #3: Własny projekt (draft) mode does not create tracked changes when typing; Recenzja umowy stays suggesting', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await openAndWait(page, hub.launchUrl);
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' });
    const docId = opened.docId;

    // Review mode (default): typing creates a tracked change
    expect(await caretAtEnd(page, 'Umowę sporządzono')).not.toBeNull();
    await page.keyboard.type(' REVMARK', { delay: 15 });
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-save-status', 'saved', { timeout: 15_000 });

    const snapReview = await mcp<{
      anchors: Array<{ visibleText: string }>;
      trackedChanges: Array<{ newText: string }>;
    }>(hub, 'inspect_document', { docId });
    expect(snapReview.trackedChanges.some((c) => c.newText.includes('REVMARK'))).toBe(true);

    // Switch to Własny projekt (draft) mode via the compact Work Mode pill popover
    await page.getByTestId('work-mode-pill').click();
    await page.getByRole('menuitemradio', { name: /Własny projekt/ }).click();
    await expect(page.getByTestId('work-mode-pill')).toContainText('Własny projekt');
    await expect(page.getByTestId('toggle-formatting-btn')).toHaveAttribute('aria-pressed', 'true');

    // Type in draft mode: text must land directly in document WITHOUT creating a tracked change
    expect(await caretAtEnd(page, 'Termin płatności')).not.toBeNull();
    await page.keyboard.type(' DRAFTMARK', { delay: 15 });
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-save-status', 'saved', { timeout: 15_000 });

    const snapDraft = await mcp<{
      anchors: Array<{ visibleText: string }>;
      trackedChanges: Array<{ newText: string }>;
    }>(hub, 'inspect_document', { docId });
    expect(snapDraft.anchors.some((a) => a.visibleText.includes('DRAFTMARK'))).toBe(true);
    expect(snapDraft.trackedChanges.some((c) => c.newText.includes('DRAFTMARK'))).toBe(false);
  } finally {
    await hub.stop();
  }
});

test('R-UX2 #4: Przywróć oryginał immediately refreshes the Folio view', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'umowa-lo.docx' });
    const docId = opened.docId;
    const snap = await mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });
    const target = snap.anchors.find((a) => a.visibleText.includes('14 dni'))!;
    expect(target).toBeTruthy();

    const res = await mcp<{ status: string }>(hub, 'propose_edit', {
      docId,
      anchorId: target.anchorId,
      oldText: '14 dni',
      newText: '99 dni',
      reason: 'Test resetu oryginału',
    });
    expect(res.status).toBe('applied');

    await openAndWait(page, hub.launchUrl);
    await expect(page.getByText('99 dni').locator('visible=true').first()).toBeVisible({ timeout: 20_000 });
    await expect(page.locator('[data-change-id]')).toHaveCount(1);

    // Open DocumentPickerModal and click „Przywróć oryginał” (confirm discard dialog)
    await page.getByRole('button', { name: /umowa-lo\.docx/ }).click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    page.once('dialog', (d) => void d.accept());
    await dialog.getByRole('button', { name: 'Przywróć oryginał' }).click();
    await expect(dialog).toBeHidden({ timeout: 15_000 });

    // Panel has 0 changes and Folio view immediately refreshes to the original (no "99 dni")
    await expect(page.locator('[data-change-id]')).toHaveCount(0, { timeout: 15_000 });
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 20_000 });
    await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 20_000 });
    await expect
      .poll(async () =>
        page.evaluate(() =>
          [...document.querySelectorAll('.ProseMirror')].map((el) => el.textContent ?? '').join('\n'),
        ),
        { timeout: 15_000 },
      )
      .not.toContain('99 dni');
  } finally {
    await hub.stop();
  }
});

test('R-UX2 #5: Footnote and header cards in folio mode are actionable, included in bulk count, resolvable live, and hub refusals show as red error banners', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-e2e-rux2-story-'));
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx')));

  const bodyXml = await zip.file('word/document.xml')!.async('string');
  zip.file(
    'word/document.xml',
    bodyXml.replace(
      '</w:p>',
      '<w:ins w:id="910" w:author="Asystent" w:date="2026-12-08T10:00:00Z"><w:r><w:t> ZMIANA_TRESCI</w:t></w:r></w:ins></w:p>',
    ),
  );
  const fnXml = await zip.file('word/footnotes.xml')!.async('string');
  const fnIns = '<w:ins w:id="911" w:author="Asystent" w:date="2026-12-08T10:00:00Z"><w:r><w:t>Przypis testowy Asystenta</w:t></w:r></w:ins>';
  zip.file(
    'word/footnotes.xml',
    fnXml.includes('</w:p>') ? fnXml.replace('</w:p>', `${fnIns}</w:p>`) : fnXml.replace(/<w:p\b([^>]*)\/>/, `<w:p$1>${fnIns}</w:p>`),
  );
  const hdrXml = await zip.file('word/header1.xml')!.async('string');
  const hdrIns = '<w:ins w:id="912" w:author="Anna Kowalska" w:date="2026-12-08T10:00:00Z"><w:r><w:t>Nagłówek strony przeciwnej</w:t></w:r></w:ins>';
  zip.file(
    'word/header1.xml',
    hdrXml.includes('</w:p>') ? hdrXml.replace('</w:p>', `${hdrIns}</w:p>`) : hdrXml.replace(/<w:p\b([^>]*)\/>/, `<w:p$1>${hdrIns}</w:p>`),
  );
  fs.writeFileSync(path.join(workspace, 'story-umowa.docx'), await zip.generateAsync({ type: 'nodebuffer' }));

  const hub = await startHub([], { workspace });
  try {
    await openAndWait(page, hub.launchUrl);
    await expect(page.locator('[data-change-id]')).toHaveCount(2, { timeout: 15_000 });

    // Bulk Assistant accept button includes BOTH body change AND Przypis
    await expect(page.getByRole('button', { name: 'Przyjmij zmiany Asystenta (2)' })).toBeVisible();

    // Footnote card has active Przyjmij / Odrzuć buttons and accepts cleanly via keyboard 'a'
    const footnoteCard = page.locator('[data-change-id]').filter({ hasText: 'Przypis' });
    await expect(footnoteCard).toHaveCount(1);
    await expect(footnoteCard.getByRole('button', { name: 'Przyjmij' })).toBeVisible();
    await expect(footnoteCard.getByRole('button', { name: 'Odrzuć' })).toBeVisible();

    await page.keyboard.press('j');
    await expect(footnoteCard).toHaveAttribute('data-selected', 'true');
    await page.keyboard.press('a');
    await expect(footnoteCard).toHaveCount(0, { timeout: 15_000 });

    // Switching to Wszystkie shows the foreign header card with active Przyjmij / Odrzuć buttons and rejects cleanly
    // (QA R4 P0: the approved footnote stays a tracked change for the client, so it is still counted in Wszystkie.)
    await page.getByRole('button', { name: /Wszystkie \(3\)/ }).click();
    const headerCard = page.locator('[data-change-id]').filter({ hasText: 'Nagłówek' });
    await expect(headerCard).toHaveCount(1);
    await headerCard.getByRole('button', { name: 'Odrzuć' }).click();
    await expect(headerCard).toHaveCount(0, { timeout: 15_000 });

    // Direct hub refusal from resolveChange (accept/reject) must render as ERROR banner (bg-danger-soft), never green
    // QA R4 P0: "Przyjmij" on an Assistant change calls `approve` (kept tracked for the client).
    await page.route('**/api/documents/*/changes/*/approve', async (route) => {
      const { active } = await api<{ active: { model: unknown; snapshot: unknown; audit: unknown } }>(
        hub,
        'GET',
        '/api/documents/active',
      );
      await route.fulfill({
        status: 200,
        contentType: 'application/json',
        body: JSON.stringify({
          model: active.model,
          snapshot: active.snapshot,
          audit: active.audit,
          result: { status: 'rejected', reason: 'Symulowana odmowa decyzji testowej.' },
          decisionMessage: 'Symulowana odmowa decyzji testowej.',
        }),
      });
    });
    const bodyCard = page.locator('[data-change-id]').filter({ hasText: 'ZMIANA_TRESCI' });
    await bodyCard.getByRole('button', { name: 'Przyjmij' }).click();
    const refusalNotice = page.locator('[role="status"]').filter({ hasText: 'Symulowana odmowa decyzji testowej.' });
    await expect(refusalNotice).toBeVisible();
    await expect(refusalNotice).toHaveClass(/bg-danger-soft/);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});

test('R-UX2 #6 + QA-Grok P1-3/P1-4: McpConnectModal shows live hub port, real bin path, --no-open for all clients, and runs propose_batch on open doc', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    await openAndWait(page, hub.launchUrl);
    await page.getByTestId('topbar-more-btn').click();
    await page.getByTestId('menu-mcp-connect').click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();

    // P1-3: dynamic presets match open document and include propose_batch (no hardcoded legacy sample contract references)
    await expect(dialog).toContainText('propose_batch');
    await expect(dialog).not.toContainText('tbl_0.r_1.c_3.p_0');
    await expect(dialog).not.toContainText('65 000 zł');

    await dialog.getByRole('button', { name: /Konfiguracja: Claude Desktop/ }).click();
    const preBlocks = dialog.locator('pre');
    await expect(preBlocks).toHaveCount(4);
    const texts = await preBlocks.allTextContents();
    for (const block of texts) {
      expect(block).not.toContain('npx');
      expect(block).toContain('bin/lex-docx-mcp.mjs');
      expect(block).not.toContain('<ścieżka-do-TropWord>');
      expect(block).toContain(String(hub.port));
      expect(block).toContain('node');
    }
    for (const mcpBlock of texts.slice(0, 3)) {
      expect(mcpBlock).toContain('--no-open');
    }
    expect(texts[3]).toContain('--claude-stop-hook');
    expect(texts[3]).toContain('"asyncRewake": true');
  } finally {
    await hub.stop();
  }
});
