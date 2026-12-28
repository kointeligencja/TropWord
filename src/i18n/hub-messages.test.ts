/** Real messages of the comparison and the audit, shown in the English window: no sentence may stay half Polish. */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { afterEach, test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { CompareVersionsModal, type CompareVersionsModalProps } from '../components/CompareVersionsModal';
import { compareVersions, type OpenChangesPolicy } from '../core/compare-versions';
import { parseDocxBuffer } from '../core/docx-model';
import { runLegalAudit } from '../core/legal-audit';
import type { DocumentModel } from '../core/types';
import { setLang, tm } from './index';

const fixtures = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures');
const file = (name: string) => fs.readFileSync(path.join(fixtures, name));

afterEach(() => setLang('pl'));

/** The program's own Polish words left in a message. Names, citations and other document text stay Polish on purpose. */
const polishLeft = (message: string): string[] => message.replace(/“[^”]*”|„[^”]*”/g, ' ').match(
  /(?<!\p{L})(?:wersj\p{L}*|zmian\p{L}*|autora|autorów|wobec|zdefiniowan\p{L}*|wykryt\p{L}*|sprawd\p{L}*|akapi\p{L}*|definicj\p{L}*|odesłan\p{L}*|cytowan\p{L}*|użyto|brak|nie|jest|został\p{L}*|oraz|lub|albo)(?!\p{L})/giu) ?? [];

const modal = (result: CompareVersionsModalProps['result']) => {
  const noop = () => undefined;
  return renderToStaticMarkup(createElement(CompareVersionsModal, {
    files: [], left: 'a.docx', right: 'b.docx', leftPolicy: null, rightPolicy: null, overwrite: false, isComparing: false, error: null, result,
    onChangeLeft: noop, onChangeRight: noop, onChangeLeftPolicy: noop, onChangeRightPolicy: noop, onChangeOverwrite: noop, onSubmit: noop, onClose: noop,
  }));
};

test('comparison: the open changes question and the result are in English', async () => {
  const run = (left?: OpenChangesPolicy, right?: OpenChangesPolicy) => compareVersions(file('edytor/umowa-lo.docx'), file('edytor/recenzja-lo.docx'), {
    author: 'Anna Nowak', openChanges: { left, right },
  });
  const refused = await run();
  assert.ok(!refused.ok);
  const accepted = await run('accept', 'accept');
  assert.ok(accepted.ok);

  setLang('en');
  assert.match(modal(refused as CompareVersionsModalProps['result']), /Version B has 3 open changes \(Jan Kowalski\)\. Choose: accept them, reject them or keep them\./);
  const shown = modal({
    ok: true, report: accepted.report, fileName: 'b.redline.docx', outputFileName: 'b.redline.docx', sizeBytes: 1,
  } as unknown as CompareVersionsModalProps['result']);
  assert.match(shown, /Version B: accepted for the comparison: 3 changes by Jan Kowalski\./);
  assert.match(shown, /Generated \d+ changes by Anna Nowak\./);
});

test('comparison: several authors, one change and no recorded author', () => {
  setLang('en');
  assert.equal(tm('Wersja A ma 1 otwartą zmianę (Jan Kowalski, bez zapisanego autora). Wersja B ma 5 otwartych zmian (Ola Zając).'),
    'Version A has 1 open change (Jan Kowalski, no recorded author). Version B has 5 open changes (Ola Zając).');
  assert.equal(tm('Wersja A: zachowano w porównaniu: 3 zmiany autora: Jan Kowalski; 1 zmianę (bez zapisanego autora); 2 zmiany autora: Ola Zając.'),
    'Version A: kept in the comparison: 3 changes by Jan Kowalski; 1 change (no recorded author); 2 changes by Ola Zając.');
  assert.equal(tm('Wersja B: odrzucono do porównania: 5 zmian autora: r.pr. Jan Kowalski.'), 'Version B: rejected for the comparison: 5 changes by r.pr. Jan Kowalski.');
  assert.equal(tm('Porównanie w trybie zachowania zmian utraciłoby 3 otwarte zmiany autora: Jan Kowalski. Wybierz przyjęcie albo odrzucenie otwartych zmian przed porównaniem.'),
    'Comparing while keeping the changes would lose 3 open changes by Jan Kowalski. Choose to accept or reject the open changes before comparing.');
  assert.equal(tm('Porównanie w trybie zachowania zmian utraciłoby 1 otwartą zmianę (bez zapisanego autora). Wybierz przyjęcie albo odrzucenie otwartych zmian przed porównaniem.'),
    'Comparing while keeping the changes would lose 1 open change (no recorded author). Choose to accept or reject the open changes before comparing.');
});

const model = (texts: string[]): DocumentModel => ({
  docId: 'd', fileName: 'x.docx', docRevision: 1, mode: 'draft', comments: [],
  blocks: texts.map((text, i) => ({
    kind: 'paragraph', anchorId: `p_${i + 1}`, locationLabel: `p_${i + 1}`, style: 'Normal', segments: [{ type: 'text', id: `s${i}`, text }],
  })),
}) as unknown as DocumentModel;

test('audit: no finding is translated halfway', async () => {
  const parties = 'zawarta w Warszawie pomiędzy Modrzew sp. z o.o. (dalej: „Zamawiający”) a Jaskółka sp. z o.o. (dalej: „Wykonawca”).';
  const documents = [
    // The defect from the walkthrough: a role from another template, next to a defined role of the same side…
    model(['UMOWA O DZIEŁO', parties, 'Zleceniobiorca odpowiada na zasadach określonych w art. 471 k.c. oraz w § 9 ust. 2 umowy.']),
    // …and a role whose side has no defined counterpart.
    model(['UMOWA O DZIEŁO', 'zawarta w Warszawie przez Modrzew sp. z o.o. (dalej: „Zamawiający”) z drugą stroną tej umowy.', 'Zleceniobiorca wykona dzieło w terminie 14 dni od dnia podpisania umowy.']),
    model(['UMOWA', parties, 'Jaskółka sp. z o.o. (dalej: „Zamawiający”) - strona druga  umowy; zob. "Załącznik" i www.example.com oraz [KWOTA], [___], 🙂 a\u200Bb.', 'Termin Aktywnej Kampanii oraz Aktywnej Kampanii liczy się od 1 - 3 dni.', '§ 1', '§ 1', 'Zgodnie z wyrokiem SN z dnia 5 marca 2019 r., I CSK 123/18, i art. 5 ust. 9.']),
  ];
  for (const name of ['word/umowa-o-dzielo-men.docx', 'word/wzor-umowy-liceum.docx', 'word/postanowienia-umowy-nfosigw.docx', 'word/regulamin-pracy-kprm.docx', 'word/formularz-ofertowy-arimr.docx', 'edytor/recenzja-lo.docx', 'edytor/fx5-lo.docx']) {
    documents.push(await parseDocxBuffer(file(name)));
  }
  setLang('en');
  const left: string[] = [];
  const titles: string[] = [];
  for (const document of documents) {
    for (const finding of runLegalAudit(document, undefined, { includeOrphanSpaces: true }).findings) {
      titles.push(tm(finding.title));
      for (const text of [finding.title, finding.description, finding.why ?? '']) {
        if (polishLeft(tm(text)).length > 0) left.push(`${tm(text)}  [${polishLeft(tm(text)).join(', ')}]`);
      }
    }
  }
  assert.ok(titles.length > 50, `only ${titles.length} findings`);
  assert.deepEqual([...new Set(left)], []);
  assert.ok(titles.includes('To check: inconsistent party role (“Zleceniobiorca” versus the defined party “Wykonawca”)'));
  assert.ok(titles.includes('To check: inconsistent party role (“Zleceniobiorca” versus the defined parties (“Zamawiający”))'));
});
