/**
 * QA package A, window side:
 * - P1-3: "Przeładuj z dysku" warns about the lawyer's unsaved edits in the editor window, whether or not the hub also
 *   asks about Assistant changes (409), and asks before the hub is called;
 * - P1-4: one red banner: the notice banner never repeats the editor window's conflict strip, the external-change
 *   banner or the hub-restart banner; the window no longer pushes its conflict to the notice banner;
 * - P2: accepting several Assistant changes at once shows one correctly inflected notice; the single-change notice
 *   stays word for word.
 */
import test, { mock } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { isDuplicateNotice, NoticeHost } from './NoticeHost';
import { pushNotice, resetNoticeStoreForTests } from '../app/notice-store';
import { ACCEPTED_MANY_MESSAGE, withKeptCommentNote, hubSessionReopenFailedMessage, RELOAD_WINDOW_EDITS_WARNING, reloadFromDiskQuestion } from '../App';
import { TopBar } from './TopBar';

const source = (file: string) => readFileSync(new URL(file, import.meta.url), 'utf8');

test('QA P1-3: the reload question names the unsaved window edits with and without the hub 409', () => {
  const before = reloadFromDiskQuestion(true, null);
  assert.match(before, /niezapisane poprawki prawnika/);
  assert.match(before, /Pobierz moją wersję/);
  assert.match(before, /odrzucić niezapisane poprawki z okna\?$/);

  const hub = 'Sesja ma 2 niezapisane zmiany Asystenta.';
  const both = reloadFromDiskQuestion(true, hub);
  assert.ok(both.startsWith(hub), 'the hub reason comes first');
  assert.ok(both.includes(RELOAD_WINDOW_EDITS_WARNING), 'and the window edits are named too');
  assert.match(both, /oraz niezapisane poprawki z okna\?$/);

  const hubOnly = reloadFromDiskQuestion(false, hub);
  assert.equal(hubOnly, `${hub}\n\nPrzeładować z dysku i odrzucić te zmiany?`, 'without window edits the old question stays');
});

test('QA P1-3: App asks about window edits before calling the hub, and a refusal stops the reload', () => {
  const app = source('../App.tsx');
  const handler = /const handleReloadFromDisk = async[\s\S]*?\n  };/.exec(app)?.[0] ?? '';
  assert.ok(handler, 'handleReloadFromDisk is in App.tsx');
  const ask = handler.indexOf('hasUnsavedWindowEdits()');
  const confirm = handler.indexOf('reloadFromDiskQuestion(true, null)');
  const call = handler.indexOf('hubClient.reloadDocument(');
  assert.ok(ask >= 0 && confirm > ask && call > confirm, 'the window edits are checked and confirmed before the hub reloads');
  assert.match(handler, /if \(!window\.confirm\(reloadFromDiskQuestion\(true, null\)\)\) return;/);
  assert.match(handler, /reloadFromDiskQuestion\(windowEdits && !windowEditsConfirmed, msg\)/);
  // The editor window reports everything the hub does not hold.
  const view = source('./FolioDocumentView.tsx');
  assert.match(view, /hasUnsavedWindowEdits: \(\) =>\s*syncRef\.current\.hasUnsaved\(\)/);
});

test('QA P1-4: the notice banner never repeats a message another red banner shows', () => {
  mock.timers.enable({ apis: ['setTimeout'] });
  try {
    resetNoticeStoreForTests();
    const reason = 'Wersja w Hubie jest nowsza (rewizja 3) niż ta w oknie (rewizja 2).';
    pushNotice(reason, 'error');
    const banner = (suppressMessages: string[]) => renderToStaticMarkup(createElement(NoticeHost, { variant: 'banner', suppressMessages }));
    assert.match(banner([]), /Wersja w Hubie jest nowsza/, 'shown when nothing else shows it');
    assert.equal(banner([reason]), '', 'not repeated under the window conflict strip');
    assert.equal(banner([`  ${reason}\n`]), '', 'whitespace does not matter');
    assert.match(banner(['Inny komunikat.']), /Wersja w Hubie jest nowsza/);
    pushNotice('Plik umowa.docx zmienił się na dysku poza TropWord.', 'error');
    assert.equal(renderToStaticMarkup(createElement(NoticeHost, { variant: 'banner', suppressExternalChangeDuplicate: true })), '');
    assert.equal(isDuplicateNotice('', ['']), false);
  } finally {
    resetNoticeStoreForTests();
    mock.timers.reset();
  }
});

test('QA P1-4: one red banner: the window keeps folio-conflict (with its buttons) but no longer pushes it as a notice', () => {
  const view = source('./FolioDocumentView.tsx');
  assert.doesNotMatch(view, /noticeRef\.current\(next\.conflict\.reason/, 'the conflict is not pushed to the notice banner');
  assert.equal((view.match(/data-testid="folio-conflict"/g) ?? []).length, 2, 'both variants keep the test id');
  assert.equal((view.match(/Pobierz moją wersję \(\.docx\)/g) ?? []).length, 2);
  assert.equal((view.match(/\{t\('Wczytaj wersję z Hubu'\)\}<\/button>/g) ?? []).length, 2);
  assert.match(view, /data-variant="secondary"[^>]*role|role="status" data-testid="folio-conflict" data-variant="secondary"/);
  const app = source('../App.tsx');
  assert.match(app, /data-testid="external-change-banner"/);
  assert.match(app, /onConflictChange=\{setFolioConflictReason\}/);
  assert.match(app, /outerAlertMessage=\{hubSessionLost \? hubSessionLost\.reason : \(externalChange\?\.message \?\? null\)\}/);
  assert.match(app, /suppressMessages=\{\[\s*\.\.\.\(folioConflictReason \? \[folioConflictReason\] : \[\]\)/);
});

test('QA P2: bulk acceptance notice is inflected; the single-change notice stays as it was', () => {
  assert.equal(ACCEPTED_MANY_MESSAGE(1), 'Przyjęto 1 zmianę. Decyzja została zapisana w historii dokumentu.');
  assert.equal(ACCEPTED_MANY_MESSAGE(2), 'Przyjęto 2 zmiany. Decyzje zostały zapisane w historii dokumentu.');
  assert.equal(ACCEPTED_MANY_MESSAGE(4), 'Przyjęto 4 zmiany. Decyzje zostały zapisane w historii dokumentu.');
  assert.equal(ACCEPTED_MANY_MESSAGE(5), 'Przyjęto 5 zmian. Decyzje zostały zapisane w historii dokumentu.');
  assert.equal(ACCEPTED_MANY_MESSAGE(12), 'Przyjęto 12 zmian. Decyzje zostały zapisane w historii dokumentu.');
  assert.equal(ACCEPTED_MANY_MESSAGE(22), 'Przyjęto 22 zmiany. Decyzje zostały zapisane w historii dokumentu.');
  const app = source('../App.tsx');
  assert.match(app, /Przyjęto zmianę\. Decyzja została zapisana w historii dokumentu\./);
  const bulk = /const handleAcceptAllAi = useStableHandler[\s\S]*?\n  \}\);/.exec(app)?.[0] ?? '';
  assert.match(bulk, /hubClient\.approveChanges\(model\.docId, changeIds\)/, 'batch approves via single hub call with one notice');
  assert.match(bulk, /if \(batch\) notify\(ACCEPTED_MANY_MESSAGE\(accepted\)\)/, 'one notice after the batch');
  assert.match(bulk, /Nie przyjęto kolejnej zmiany/, 'an honest error when a change was not applied');
});

test('QA R2 NEW-1 / NEW-3: hubSessionLost suppresses duplicate folio-conflict, shows honest reopen text and TopBar status', () => {
  const view = source('./FolioDocumentView.tsx');
  assert.match(view, /\{conflict && !sessionLost && \(outerAlertMessage \?/);
  const app = source('../App.tsx');
  assert.match(app, /sessionLost=\{Boolean\(hubSessionLost\)\}/);
  assert.match(app, /hubSessionLost=\{!redlinePreview && Boolean\(hubSessionLost\)\}/);

  const cleanErr = hubSessionReopenFailedMessage('umowa.docx', 'Plik nie istnieje', false);
  assert.match(cleanErr, /nie ma niezapisanych poprawek/);
  assert.doesNotMatch(cleanErr, /Twoje poprawki z okna nie zostały zapisane/);

  const dirtyErr = hubSessionReopenFailedMessage('umowa.docx', 'Plik nie istnieje', true);
  assert.match(dirtyErr, /Twoje poprawki z okna nie zostały zapisane/);

  const noop = () => undefined;
  const topBarLostHtml = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'umowa.docx',
    mode: 'review',
    wsConnected: true,
    folioSync: { status: 'saved', holding: false, installing: false, switching: false },
    hubSessionLost: true,
    isSaving: false,
    sidebarOpen: false,
    onOpenDocPicker: noop,
    onChangeMode: noop,
    onOpenMcpModal: noop,
    onSaveWorkingCopy: noop,
    onOpenExportModal: noop,
    onToggleSidebar: noop,
  }));
  assert.ok(topBarLostHtml.includes('Brak sesji w Hubie'), topBarLostHtml);
  assert.ok(!topBarLostHtml.includes('Poprawki zapisane w Hubie'), 'must never show green Zapisano when hub session is lost');
});

test('D15: a single accept or reject notice ends with the hub sentence about a comment kept in place (from the reply field)', () => {
  const base = 'Odrzucono zmianę. Decyzja została zapisana w historii dokumentu.';
  assert.equal(withKeptCommentNote(base, undefined), base);
  assert.equal(withKeptCommentNote(base, ''), base);
  assert.equal(withKeptCommentNote(base, 'Komentarz Anna Kawka zostawiono w akapicie 59.'), `${base} Komentarz Anna Kawka zostawiono w akapicie 59.`);
  assert.equal(
    withKeptCommentNote(base, 'Komentarze zostawione w miejscu usuniętego tekstu: 2 (akapit 51).'),
    `${base} Komentarze zostawione w miejscu usuniętego tekstu: 2 (akapit 51).`,
  );
  const app = source('../App.tsx');
  assert.match(app, /withKeptCommentNote\(t\('Odrzucono zmianę\. Decyzja została zapisana w historii dokumentu\.'\), out\.retainedCommentsNote\)/);
  assert.match(app, /withKeptCommentNote\(t\('Przyjęto zmianę\. Decyzja została zapisana w historii dokumentu\.'\), out\.retainedCommentsNote\)/);
  assert.doesNotMatch(app, /Komentarz\(\?:e/, 'the window no longer scrapes the hub sentence out of decisionMessage');
});
