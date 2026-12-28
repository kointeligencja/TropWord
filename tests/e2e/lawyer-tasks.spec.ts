/**
 * E2E (Chromium): "Zadania dla Asystenta" (1A live selection + 1B private task queue + Option B floating pill + dictation-first UX).
 *
 * Verifies:
 * 1. Text selection on A4 -> Option B floating pill appears -> click "Zleć Asystentowi" -> textarea auto-focused ->
 *    multi-line Polish dictated text (bare Enter = newline, ⌘↵/Ctrl+↵ = submit) -> #1 right-margin badge style,
 *    zero dirty/autosave (`data-save-status="saved"`), bottom-right 💬 comment count untouched.
 * 2. MCP `inspect_document` returns `lawyerSelection` + `lawyerInstructions` -> `propose_batch` with `instructionIds`
 *    transitions task `open` -> `proposed` -> accepting the change transitions task -> `done`.
 * 3. Right-click "Zleć Asystentowi…" and `⌘⇧.` shortcut open the composer cleanly.
 * 4. Narrow `830×900` split-screen layout: floating pill & inspector tasks section have zero clipping/overflow.
 * 5. Direct dictation/paste into a body paragraph on A4 works cleanly without being dropped.
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub } from './hub';

async function openAndWait(page: Page, url: string, width = 1440, height = 900) {
  await page.setViewportSize({ width, height });
  await page.goto(url);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({
    timeout: 20_000,
  });
}

/** Selects text inside the first visible body paragraph matching `needle` by dragging across its rendered text rect. */
async function dragSelectInBodyParagraph(page: Page, needle: string): Promise<void> {
  const para = page
    .locator('.lexdocx-folio .layout-page .layout-page-content .layout-paragraph[data-para-id]')
    .filter({ hasText: needle })
    .first();
  await expect(para).toBeVisible({ timeout: 15_000 });
  // Resizing the window repaints the pages, which can detach the paragraph between two steps: take it again.
  let box: Awaited<ReturnType<typeof para.boundingBox>> = null;
  await expect(async () => {
    await para.scrollIntoViewIfNeeded({ timeout: 2_000 });
    box = await para.boundingBox();
    expect(box).toBeTruthy();
  }).toPass({ timeout: 15_000 });
  const y = box!.y + Math.min(box!.height / 2, 10);
  const startX = box!.x + 12;
  const endX = box!.x + Math.min(box!.width - 12, 180);
  await page.mouse.move(startX, y);
  await page.mouse.down();
  await page.mouse.move(endX, y, { steps: 6 });
  await page.mouse.up();
}

test('Zadania dla Asystenta: Option B pill, dictation-first composer, MCP inspect+propose_batch lifecycle, right-click, ⌘⇧., 830px split-screen, and A4 paste', async ({
  page,
}) => {
  const hub = await startHub(['recenzja-lo']);
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', {
      filePath: 'recenzja-lo.docx',
    });
    const docId = opened.docId;

    await openAndWait(page, hub.launchUrl, 1440, 900);

    // At 0 tasks, lawyer-tasks-section is completely absent (100% identical to pre-feature UI).
    await expect(page.getByTestId('lawyer-tasks-section')).toHaveCount(0);

    // Record initial bottom-right 💬 comment count to prove zero confusion with Word comments.
    const commentsBtn = page.getByTestId('canvas-comments-btn');
    await expect(commentsBtn).toBeVisible();
    const initialCommentCountText = (await commentsBtn.textContent())?.trim();

    // 1. Drag-select text in body paragraph containing "14 dni" -> Option B floating pill appears.
    await dragSelectInBodyParagraph(page, '14 dni');
    const pill = page.getByTestId('selection-task-pill');
    await expect(pill).toBeVisible({ timeout: 5_000 });

    // Wait briefly for 180 ms debounced 1A WebSocket selection to reach the Hub.
    await expect
      .poll(
        async () => {
          const insp = await mcp<{ lawyerSelection?: { kind: string; quote: string; stableIds: string[] } }>(
            hub,
            'inspect_document',
            { docId },
          );
          return insp.lawyerSelection?.kind === 'range' && insp.lawyerSelection.stableIds.length > 0;
        },
        { timeout: 5_000 },
      )
      .toBe(true);

    // Click "Zleć Asystentowi" on Option B floating pill -> textarea auto-focused!
    await page.getByTestId('selection-pill-assign').click();
    const textarea = page.getByTestId('task-composer-textarea');
    await expect(textarea).toBeVisible();
    await expect(textarea).toBeFocused();

    // Dictation-first ergonomics: bare Enter inserts a newline and does NOT prematurely submit.
    await textarea.fill('Zmień termin płatności na 21 dni.');
    await textarea.press('Enter');
    await textarea.type('Dodaj zastrzeżenie o dniach roboczych.');
    await expect(textarea).toBeVisible();
    const draftVal = await textarea.inputValue();
    expect(draftVal).toContain('\n');

    // Submit with ControlOrMeta+Enter!
    const modKey = process.platform === 'darwin' ? 'Meta' : 'Control';
    await textarea.press(`${modKey}+Enter`);

    // Verify #1 task card appears, #1 right-margin marker style is mounted, save-status stays saved, 💬 count unchanged.
    const taskCard = page.getByTestId('task-card').first();
    await expect(taskCard).toBeVisible({ timeout: 10_000 });
    await expect(taskCard).toContainText('#1');
    await expect(taskCard).toContainText('Otwarte');
    await expect(taskCard).toContainText('Zmień termin płatności na 21 dni.');
    await expect(taskCard).toContainText('Dodaj zastrzeżenie o dniach roboczych.');

    const markerStyle = page.getByTestId('task-marker-style');
    await expect(markerStyle).toHaveCount(1);
    const markerCss = (await markerStyle.textContent()) ?? '';
    expect(markerCss).toContain('content: "#1"');
    expect(markerCss).toContain('::after');
    expect(markerCss).not.toContain('::before');

    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-save-status', 'saved');
    expect((await commentsBtn.textContent())?.trim()).toBe(initialCommentCountText);

    // 1b. Live push dispatch: when a watcher attaches to GET /api/instructions/wait, UI flips to "Asystent nasłuchuje"
    // and clicking "Wyślij do Asystenta (1)" wakes the watcher immediately with the open task!
    await expect(page.getByTestId('lawyer-tasks-listener-status')).toHaveAttribute('data-listening', 'false');
    const waitFetch = api<{ ok?: boolean; event?: { tasks: Array<{ seq: number; instruction: string }> } }>(
      hub,
      'GET',
      '/api/instructions/wait?watcherId=e2e_watch_1&timeoutMs=15000',
    );

    await expect(page.getByTestId('lawyer-tasks-listener-status')).toHaveAttribute('data-listening', 'true', {
      timeout: 5_000,
    });
    const dispatchBtn = page.getByTestId('lawyer-tasks-dispatch');
    await expect(dispatchBtn).toBeVisible();
    await expect(dispatchBtn).toContainText('Wyślij do Asystenta (1)');
    await dispatchBtn.click();

    const waited = await waitFetch;
    expect(waited.ok).toBe(true);
    expect(waited.event?.tasks.length).toBe(1);
    expect(waited.event?.tasks[0]?.seq).toBe(1);
    expect(waited.event?.tasks[0]?.instruction).toContain('Zmień termin płatności na 21 dni.');

    // 1c. Composer direct "Wyślij (⌘⇧↵)" button: creates a new task AND dispatches ONLY that single task right away.
    const waitSingleFetch = api<{ ok?: boolean; event?: { tasks: Array<{ seq: number; instruction: string }> } }>(
      hub,
      'GET',
      '/api/instructions/wait?watcherId=e2e_watch_2&afterSeq=1&timeoutMs=15000',
    );
    await expect(page.getByTestId('lawyer-tasks-listener-status')).toHaveAttribute('data-listening', 'true', {
      timeout: 5_000,
    });
    await dragSelectInBodyParagraph(page, 'dwóch');
    await expect(pill).toBeVisible({ timeout: 5_000 });
    await page.getByTestId('selection-pill-assign').click();
    const composer2 = page.getByTestId('task-composer-textarea');
    await expect(composer2).toBeVisible();
    await composer2.fill('Szybka poprawka wysłana od razu z formularza.');
    const sendNowBtn = page.getByTestId('task-composer-submit-and-send');
    await expect(sendNowBtn).toBeVisible();
    await sendNowBtn.click();

    const waitedSingle = await waitSingleFetch;
    expect(waitedSingle.ok).toBe(true);
    expect(waitedSingle.event?.tasks.length).toBe(1);
    expect(waitedSingle.event?.tasks[0]?.seq).toBe(2);
    expect(waitedSingle.event?.tasks[0]?.instruction).toBe('Szybka poprawka wysłana od razu z formularza.');
    // Delete task #2 so subsequent assertions on task #1 stay clean.
    await page.locator('[data-testid="task-card"]').filter({ hasText: '#2' }).getByTestId('task-delete-btn').click();

    // 2. MCP inspect_document sees both lawyerSelection + lawyerInstructions -> propose_batch links task -> open -> proposed -> accept -> done!
    const insp = await mcp<{
      anchors: Array<{ anchorId: string; stableId?: string; visibleText: string }>;
      lawyerSelection?: { quote: string; stableIds: string[] };
      lawyerInstructions?: Array<{ id: string; seq: number; status: string }>;
      openInstructionsCount?: number;
    }>(hub, 'inspect_document', { docId });

    expect(insp.lawyerSelection).toBeTruthy();
    expect(insp.openInstructionsCount).toBe(1);
    expect(insp.lawyerInstructions?.length).toBe(1);
    const taskId = insp.lawyerInstructions![0]!.id;
    const payAnchor = insp.anchors.find((a) => a.visibleText.includes('14 dni'))!;
    expect(payAnchor?.stableId).toBeTruthy();

    const batchRes = await mcp<{ status: string; steps: Array<{ changeId?: string; linkedInstructionIds?: string[] }> }>(
      hub,
      'propose_batch',
      {
        docId,
        steps: [
          {
            stepId: 's1',
            tool: 'propose_edit',
            args: {
              anchorId: payAnchor.stableId!,
              oldText: '14 dni',
              newText: '21 dni roboczych',
              reason: 'Wydłużenie terminu zgodnie z zadaniem prawnika.',
              instructionIds: [taskId],
            },
          },
        ],
      },
    );
    expect(batchRes.status).toBe('applied');
    expect(batchRes.steps[0]?.linkedInstructionIds).toEqual([taskId]);

    // Task card live-updates to compact collapsible "Zaproponowane (1)" group via WebSocket.
    const proposedToggle = page.getByTestId('lawyer-tasks-proposed-toggle');
    await expect(proposedToggle).toContainText('Zaproponowane (1)', { timeout: 10_000 });
    await proposedToggle.click();
    const proposedCard = page.getByTestId('lawyer-tasks-proposed-group').getByTestId('task-card').first();
    await expect(proposedCard).toContainText('Zaproponowane');
    await expect(proposedCard.getByTestId('task-see-change-btn')).toBeVisible();

    // Accept the Assistant change in InspectorPanel -> task transitions to "Zrobione"!
    const changeCard = page.locator(`[data-change-id="${batchRes.steps[0]!.changeId!}"]`).first();
    await expect(changeCard).toBeVisible({ timeout: 10_000 });
    await changeCard.getByRole('button', { name: /Przyjmij/i }).click();

    await expect(page.getByTestId('lawyer-tasks-done-toggle')).toContainText('Zrobione (1)', { timeout: 10_000 });

    // 3a. Verify right-click native Folio context menu "Zleć Asystentowi…" opens composer.
    const para2 = page
      .locator('.lexdocx-folio .layout-page .layout-page-content .layout-paragraph[data-para-id]')
      .filter({ hasText: 'dwóch' })
      .first();
    await para2.scrollIntoViewIfNeeded();
    await para2.click({ button: 'right' });
    const ctxItem = page.getByRole('menuitem', { name: 'Zleć Asystentowi…' });
    await expect(ctxItem).toBeVisible({ timeout: 5_000 });
    await ctxItem.click();
    await expect(page.getByTestId('task-composer-textarea')).toBeVisible();
    await expect(page.getByTestId('task-composer-textarea')).toBeFocused();
    await page.getByTestId('task-composer-textarea').press('Escape');
    await expect(page.getByTestId('task-composer')).toHaveCount(0);

    // 3b. Verify keyboard shortcut ⌘⇧. (`ControlOrMeta+Shift+Period`) opens composer cleanly.
    await dragSelectInBodyParagraph(page, 'dwóch');
    await expect(pill).toBeVisible({ timeout: 5_000 });
    await page.keyboard.press(`${modKey}+Shift+Period`);
    await expect(page.getByTestId('task-composer-textarea')).toBeVisible();
    await expect(page.getByTestId('task-composer-textarea')).toBeFocused();
    await page.getByTestId('task-composer-textarea').press('Escape');
    await expect(page.getByTestId('task-composer')).toHaveCount(0);

    // 4. Narrow 830×900 split-screen layout: no clipping of floating pill or horizontal overflow of task section.
    await page.setViewportSize({ width: 830, height: 900 });
    await dragSelectInBodyParagraph(page, 'dwóch');
    await expect(pill).toBeVisible({ timeout: 5_000 });
    const pillBox = await pill.boundingBox();
    expect(pillBox).toBeTruthy();
    expect(pillBox!.x).toBeGreaterThanOrEqual(0);
    expect(pillBox!.x + pillBox!.width).toBeLessThanOrEqual(830);

    const sectionOverflow = await page.getByTestId('lawyer-tasks-section').evaluate((el) => ({
      scrollWidth: el.scrollWidth,
      clientWidth: el.clientWidth,
    }));
    expect(sectionOverflow.scrollWidth).toBeLessThanOrEqual(sectionOverflow.clientWidth + 2);

    // 5. Dictation (trusted beforeinput insertText) directly into a paragraph on the A4 page works without being dropped.
    await page.setViewportSize({ width: 1440, height: 900 });
    await para2.scrollIntoViewIfNeeded();
    await para2.click();
    await page.keyboard.insertText(' podyktowana klauzula testowa');
    await expect(page.getByTestId('folio-dropped-input')).toHaveCount(0);
    await expect(
      page.locator('.lexdocx-folio .layout-page .layout-page-content').filter({ hasText: 'podyktowana klauzula testowa' }).first(),
    ).toBeVisible({ timeout: 10_000 });
    await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({
      timeout: 15_000,
    });
    const afterDictation = await mcp<{ anchors: Array<{ visibleText: string }> }>(hub, 'inspect_document', { docId });
    expect(afterDictation.anchors.some((a) => a.visibleText.includes('podyktowana klauzula testowa'))).toBe(true);
  } finally {
    await hub.stop();
  }
});

test('lawyer tasks QA polish: ⌘⇧. idle in search input, stacked delete undo, text_changed repin, retarget keeps the draft, comment jump', async ({
  page,
}) => {
  const hub = await startHub(['recenzja-lo']);
  const modKey = process.platform === 'darwin' ? 'Meta' : 'Control';
  try {
    const opened = await api<{ docId: string }>(hub, 'POST', '/api/documents/open', {
      filePath: 'recenzja-lo.docx',
    });
    const docId = opened.docId;

    await openAndWait(page, hub.launchUrl, 1440, 900);

    // 1. ⌘⇧. must NOT open composer while Inspector search input has focus.
    await dragSelectInBodyParagraph(page, '14 dni');
    await expect(page.getByTestId('selection-task-pill')).toBeVisible({ timeout: 5_000 });
    await page.getByTestId('inspector-filter-toggle').click();
    const searchInput = page.getByTestId('review-search-input');
    await expect(searchInput).toBeVisible();
    await searchInput.focus();
    await page.keyboard.press(`${modKey}+Shift+Period`);
    await expect(page.getByTestId('task-composer')).toHaveCount(0);
    await page.getByTestId('inspector-filter-toggle').click();

    // 2. Choosing another passage keeps the unsaved dictation draft, without a question; the task then concerns that passage.
    await dragSelectInBodyParagraph(page, '14 dni');
    await page.getByTestId('selection-pill-assign').click();
    const composer = page.getByTestId('task-composer-textarea');
    const longDraft =
      'Proszę bardzo dokładnie doprecyzować termin płatności oraz dodać zastrzeżenie o odsetkach ustawowych za opóźnienie w transakcjach handlowych.';
    await composer.fill(longDraft);

    let dialogs = 0;
    page.on('dialog', async (dialog) => {
      dialogs += 1;
      await dialog.dismiss();
    });
    await dragSelectInBodyParagraph(page, 'dwóch');
    await page.getByTestId('selection-pill-assign').click();
    await expect(page.getByTestId('task-composer')).toContainText('sporządzono');
    await expect(composer).toHaveValue(longDraft);
    expect(dialogs).toBe(0);
    await dragSelectInBodyParagraph(page, '14 dni');
    await page.getByTestId('selection-pill-assign').click();
    await expect(composer).toHaveValue(longDraft);

    // Submit task #1 and add task #2.
    await composer.press(`${modKey}+Enter`);
    await expect(page.getByTestId('task-card')).toHaveCount(1, { timeout: 5_000 });

    await dragSelectInBodyParagraph(page, 'dwóch');
    await page.getByTestId('selection-pill-assign').click();
    await page.getByTestId('task-composer-textarea').fill('Drugie zadanie do testu cofania.');
    await page.getByTestId('task-composer-textarea').press(`${modKey}+Enter`);
    await expect(page.getByTestId('task-card')).toHaveCount(2, { timeout: 5_000 });

    // 3. Delete #1 then immediately delete #2 -> clicking Cofnij twice restores BOTH #2 and #1 with exact seqs.
    await page.locator('[data-testid="task-card"]').filter({ hasText: '#1' }).getByTestId('task-delete-btn').click();
    await expect(page.getByTestId('task-card')).toHaveCount(1, { timeout: 5_000 });
    await page.locator('[data-testid="task-card"]').filter({ hasText: '#2' }).getByTestId('task-delete-btn').click();
    await expect(page.getByTestId('task-card')).toHaveCount(0, { timeout: 5_000 });

    await expect(page.getByTestId('info-toast-action')).toBeVisible({ timeout: 5_000 });
    await page.getByTestId('info-toast-action').click(); // restores #2
    await expect(page.getByTestId('task-card')).toHaveCount(1, { timeout: 5_000 });
    await expect(page.getByTestId('task-card').first()).toContainText('#2');
    await expect(page.getByTestId('info-toast-action')).toBeVisible({ timeout: 5_000 });
    await page.getByTestId('info-toast-action').click(); // restores #1
    await expect(page.getByTestId('task-card')).toHaveCount(2, { timeout: 5_000 });
    await expect(page.locator('[data-testid="task-card"]').filter({ hasText: '#1' })).toHaveCount(1);
    await expect(page.locator('[data-testid="task-card"]').filter({ hasText: '#2' })).toHaveCount(1);

    // 4. Comment-linked task shows "Zobacz komentarz" in Zaproponowane group.
    const insp = await mcp<{
      anchors: Array<{ anchorId: string; stableId?: string; visibleText: string }>;
      lawyerInstructions?: Array<{ id: string; seq: number }>;
    }>(hub, 'inspect_document', { docId });
    const task2 = insp.lawyerInstructions!.find((t) => t.seq === 2)!;
    const targetAnchor = insp.anchors.find((a) => a.visibleText.includes('dwóch'))!;
    const commentRes = await mcp<{ status: string }>(hub, 'propose_comment', {
      docId,
      anchorId: targetAnchor.stableId!,
      quote: 'dwóch',
      body: 'Komentarz Asystenta powiązany z zadaniem #2.',
      category: 'suggestion',
      instructionIds: [task2.id],
    });
    expect(commentRes.status).toBe('applied');
    const proposedToggle = page.getByTestId('lawyer-tasks-proposed-toggle');
    await expect(proposedToggle).toContainText('Zaproponowane (1)', { timeout: 10_000 });
    await proposedToggle.click();
    const seeCommentBtn = page.getByTestId('lawyer-tasks-proposed-group').getByTestId('task-see-comment-btn');
    await expect(seeCommentBtn).toBeVisible();
    await seeCommentBtn.click();
    await expect(page.getByTestId('inspector-comment-card').first()).toBeVisible();

    // 5. Editing the pinned paragraph triggers text_changed warning WITH a working "Przypnij do zaznaczenia" button.
    const para1 = page
      .locator('.lexdocx-folio .layout-page .layout-page-content .layout-paragraph[data-para-id]')
      .filter({ hasText: '14 dni' })
      .first();
    await para1.scrollIntoViewIfNeeded();
    await dragSelectInBodyParagraph(page, '14 dni');
    await page.keyboard.insertText('30 dni');
    await expect(page.getByTestId('folio-save-status').getByText('Poprawki zapisane w Hubie')).toBeVisible({
      timeout: 15_000,
    });
    const anchorWarning = page.getByTestId('task-anchor-warning');
    await expect(anchorWarning).toBeVisible({ timeout: 10_000 });
    const repinBtn = anchorWarning.getByTestId('task-repin-btn');
    await expect(repinBtn).toBeVisible();
    await dragSelectInBodyParagraph(page, '30 dni');
    await expect(repinBtn).toBeEnabled({ timeout: 5_000 });
    await repinBtn.click();
    await expect(page.getByTestId('task-anchor-warning')).toHaveCount(0, { timeout: 10_000 });
  } finally {
    await hub.stop();
  }
});
