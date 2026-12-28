import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import type { TrackedChangeSummary } from '../core/types';

const sentence = 'Zmiana w miejscu Treść główna (wstawiona kontrolka treści) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.';

function change(author: string): TrackedChangeSummary {
  return {
    changeId: `chg-${author}`,
    anchorId: 'p_001',
    locationLabel: 'Treść główna',
    kind: 'edit',
    author,
    date: '2026-01-01T00:00:00Z',
    oldText: '',
    newText: 'Klauzula',
    reason: '',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
    resolutionMessage: sentence,
  };
}

function cleanExportHtml(author: string): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: 'r.pr. Jan Kowalski',
    openVerificationFlags: 0,
    trackedChanges: [change(author)],
    initialMode: 'clean',
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('eksport nie powinien ruszyć')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
}

test('M7 a blocked content control of any author disables the clean export before it is requested', () => {
  for (const author of ['Asystent', 'r.pr. Jan Kowalski', 'Anna Nowak']) {
    const html = cleanExportHtml(author);
    assert.equal(html.includes(sentence), true, author);
    const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0];
    assert.ok(button, author);
    assert.match(button.replace(/"[^"]*"|'[^']*'/g, ''), /\sdisabled(?=[=\s>])/, author);
  }
});

test('N5 the export screen names no file format and describes both reasons for a clean-export block', () => {
  const html = cleanExportHtml('Anna Nowak');
  const source = fs.readFileSync(new URL('../components/ExportClientModal.tsx', import.meta.url), 'utf8');
  assert.equal(html.includes('OOXML'), false);
  assert.equal(source.includes('OOXML'), false);
  assert.equal(source.includes('pakietu ZIP'), false);
  assert.match(html, /otwarta zmiana innego autora/);
  assert.match(html, /zmiana, której TropWord nie potrafi rozstrzygnąć/);
  assert.match(source, /countText\(result\.leakAudit\.scannedFiles, 'część', 'części', 'części'\)/);
});
