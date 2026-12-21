/**
 * Niewiadome 1-10 z docs/PLAN-folio.md ("Niewiadome do R0"). Kazda jest testem albo mala sonda z wynikiem liczbowym
 * (zapisywanym przez record() do out/engine-gate/<id>.json i na stdout); wyniki trafiaja do docs/ADR-003-folio.md.
 * Niewiadome 6, 7 i 8 dotycza przegladarki: tu sprawdzamy tylko to, co da sie ustalic w Node (zrodlo paczek, pliki),
 * a reszta jest oznaczona NIESPRAWDZONE w ADR-003 z propozycja sprawdzenia w R3.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { compareParts, diffPackages, extractRawRevisionElements, listRevisions, nonTextInventory } from '../../src/core/canon-xml';
import { parseDocxBuffer } from '../../src/core/docx-model';
import { AI, JAN, FolioSession, buildPackage, canonOf, compareDocument, fixture, loadParts, partText, record, revisionsBy } from './helpers';

const ROOT = path.join(import.meta.dirname, '..', '..');

const paraIdsOf = (xml: string): string[] => [...xml.matchAll(/<w:p\b[^>]*?\bw14:paraId="([0-9A-Fa-f]+)"/g)].map((match) => match[1]);
const paragraphCount = (xml: string): number => (xml.match(/<w:p[ >]/g) ?? []).length;

// ---------------------------------------------------------------------------------------------------------------------
test('N1 foreign elements after a full rewrite: byte-identical or only canonically identical?', async () => {
  const scenarios: Record<string, (s: FolioSession) => unknown> = {
    'no edit': () => 0,
    'edit in another paragraph': (s) => s.propose('7 dni', '10 dni').ok,
    'edit in the same paragraph as a foreign insertion': (s) => s.propose('5%', '3%').ok,
    'edit in the paragraph with a foreign deletion+insertion': (s) => s.propose('doręczenia faktury', 'otrzymania faktury').ok,
    'comment': (s) => s.comment('Umowę sporządzono', 'uwaga').ok,
    'reply in thread': (s) => s.reply('Czy 10%', 'odp').ok,
    'header change': (s) => s.propose('nr 7/2026', 'nr 8/2026', { story: 'header' }).ok,
    'deleteComments (forces full repack)': (s) => s.reviewer.deleteComments({ ids: s.comments().map((c) => c.id) }).deleted.length,
  };
  const original = await canonOf(fixture('recenzja-lo'));
  const janRaw = extractRawRevisionElements(original.documentXml, JAN);
  const janCanon = listRevisions(original.parts).filter((r) => r.author === JAN).map((r) => JSON.stringify([r.kind, r.id, r.author, r.date, r.canon]));
  assert.equal(janRaw.length, 3);
  const rows: Record<string, unknown> = {};
  const changedParagraphsOutsideEdit: Record<string, number> = {};
  const changedParagraphsBeyondIds: Record<string, number> = {};
  const folioMarkers: Record<string, number> = {};
  const stripIds = (xml: string) => xml.replace(/ w14:(paraId|textId)="[0-9A-Fa-f]+"/g, '');
  for (const [name, run] of Object.entries(scenarios)) {
    const session = await FolioSession.open(fixture('recenzja-lo'));
    run(session);
    const saved = await canonOf(await session.save());
    const byteIdentical = janRaw.filter((element) => saved.documentXml.includes(element)).length;
    const savedCanon = listRevisions(saved.parts).filter((r) => r.author === JAN).map((r) => JSON.stringify([r.kind, r.id, r.author, r.date, r.canon]));
    const canonIdentical = janCanon.filter((signature) => savedCanon.includes(signature)).length;
    const parts = diffPackages(original.parts, saved.parts);
    rows[name] = { saveKind: session.lastSave, janByteIdentical: `${byteIdentical}/3`, janCanonicalIdentical: `${canonIdentical}/3`, partsByteDiff: parts.byteDiff, partsCanonDiff: parts.canonDiff };
    // akapity poza edytowanym, ktorych bajty sie zmienily (np. dopisane w14:paraId/textId)
    const before = original.documentXml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
    const after = saved.documentXml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
    changedParagraphsOutsideEdit[name] = before.length === after.length ? before.filter((p, i) => p !== after[i]).length : -1;
    changedParagraphsBeyondIds[name] = before.length === after.length ? before.filter((p, i) => stripIds(p) !== stripIds(after[i])).length : -1;
    folioMarkers[name] = (saved.documentXml.match(/\bfolio:/g) ?? []).length;
    if (name !== 'no edit' && name !== 'header change') assert.equal(canonIdentical, 3, `${name}: Jan canonical identity`);
    if (name === 'no edit' || name === 'edit in another paragraph') assert.equal(byteIdentical, 3, `${name}: Jan bytes`);
  }
  record('N1', { rows, paragraphsWhoseBytesChanged: changedParagraphsOutsideEdit, paragraphsWhoseBytesChangedBeyondParaIdTextId: changedParagraphsBeyondIds, folioAttributeOccurrencesInDocumentXml: folioMarkers, paragraphsInFixture: (original.documentXml.match(/<w:p[ >]/g) ?? []).length, janElementsInFixture: janRaw.length });
});

// ---------------------------------------------------------------------------------------------------------------------
test('N2 minimal packages (only word/document.xml, like the hub tests) open, edit and save in folio', async () => {
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body><w:p><w:r><w:t>Kara wynosi 10% wynagrodzenia.</w:t></w:r></w:p></w:body></w:document>`;
  const contentTypes = `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
  const rootRels = `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
  const variants: Record<string, Record<string, string>> = {
    'V1 only word/document.xml (hub test shape)': { 'word/document.xml': doc },
    'V2 + [Content_Types].xml': { 'word/document.xml': doc, '[Content_Types].xml': contentTypes },
    'V3 + _rels/.rels, no content types': { 'word/document.xml': doc, '_rels/.rels': rootRels },
    'V4 content types + _rels/.rels (smallest valid OPC package)': { 'word/document.xml': doc, '[Content_Types].xml': contentTypes, '_rels/.rels': rootRels },
  };
  const rows: Record<string, unknown> = {};
  for (const [name, parts] of Object.entries(variants)) {
    const row: Record<string, unknown> = {};
    try {
      const session = await FolioSession.open(await buildPackage(parts));
      row.opened = true;
      row.blocks = session.reviewer.snapshot().blocks.length;
      row.proposalApplied = session.propose('10%', '20%').ok;
      const saved = await session.save();
      row.saved = true;
      row.saveKind = session.lastSave;
      const out = await loadParts(saved);
      row.outputParts = [...out.keys()].sort();
      row.outputHasTrackedChange = revisionsBy(out, AI).length > 0;
    } catch (error) {
      row.opened = row.opened ?? false;
      row.error = String((error as Error).message).slice(0, 160);
    }
    rows[name] = row;
  }
  const opened = Object.values(rows).filter((row) => (row as { opened?: boolean }).opened).length;
  record('N2', { variantsOpened: `${opened}/${Object.keys(variants).length}`, rows });
  assert.ok((rows['V4 content types + _rels/.rels (smallest valid OPC package)'] as { opened?: boolean }).opened, 'the smallest valid OPC package opens');
});

// ---------------------------------------------------------------------------------------------------------------------
test('N3 w:id of revisions and w14:paraId persist across save and reopen', async () => {
  const original = await canonOf(fixture('recenzja-lo'));
  assert.equal(paraIdsOf(original.documentXml).length, 0, 'LibreOffice fixture has no paraIds');
  const first = await FolioSession.open(fixture('recenzja-lo'));
  first.propose('7 dni', '10 dni');
  first.propose('5%', '3%');
  const bytes1 = await first.save();
  const saved1 = await canonOf(bytes1);
  const ids1 = paraIdsOf(saved1.documentXml);
  const revIds1 = listRevisions(saved1.parts).filter((r) => r.part === 'word/document.xml').map((r) => `${r.author}:${r.kind}:${r.id}`);
  // ponowne otwarcie bez zmian i zapis
  const second = await FolioSession.open(bytes1);
  const changesSeen = second.changes().map((c) => ({ author: c.author, id: c.id }));
  const saved2 = await canonOf(await second.save());
  // ponowne otwarcie z kolejna edycja
  const third = await FolioSession.open(bytes1);
  third.propose('Umowę sporządzono', 'Umowę zawarto');
  const saved3 = await canonOf(await third.save());
  const ids2 = paraIdsOf(saved2.documentXml);
  const ids3 = paraIdsOf(saved3.documentXml);
  const revIds2 = listRevisions(saved2.parts).filter((r) => r.part === 'word/document.xml').map((r) => `${r.author}:${r.kind}:${r.id}`);
  const revIds3 = listRevisions(saved3.parts).filter((r) => r.part === 'word/document.xml').map((r) => `${r.author}:${r.kind}:${r.id}`);
  const xmlIdsOfAssistant = new Set(listRevisions(saved1.parts).filter((r) => r.author === AI).map((r) => Number(r.id)));
  const apiIdsOfAssistant = changesSeen.filter((c) => c.author === AI).map((c) => c.id);
  const allIds = listRevisions(saved1.parts).filter((r) => r.part === 'word/document.xml' && ['w:ins', 'w:del'].includes(r.kind)).map((r) => r.id);
  record('N3', {
    paragraphs: paragraphCount(saved1.documentXml),
    paraIdsAfterFirstSave: ids1.length,
    paraIdsStableAfterReopenSave: `${ids1.filter((id, i) => ids2[i] === id).length}/${ids1.length}`,
    paraIdsStableAfterReopenAndEdit: `${ids1.filter((id) => ids3.includes(id)).length}/${ids1.length}`,
    revisionIdsStableAfterReopenSave: `${revIds1.filter((id) => revIds2.includes(id)).length}/${revIds1.length}`,
    revisionIdsKeptAfterReopenAndEdit: `${revIds1.filter((id) => revIds3.includes(id)).length}/${revIds1.length}`,
    apiChangeIdsEqualXmlWId: apiIdsOfAssistant.length > 0 && apiIdsOfAssistant.every((id) => xmlIdsOfAssistant.has(id)),
    duplicateRevisionIds: allIds.length - new Set(allIds).size,
  });
  assert.ok(ids1.length > 0);
  assert.deepEqual(ids2, ids1);
  assert.ok(ids1.every((id) => ids3.includes(id)));
  assert.deepEqual(revIds2, revIds1);
  assert.ok(revIds1.every((id) => revIds3.includes(id)));
  assert.equal(allIds.length, new Set(allIds).size);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N4 refuse-cross-author against the lawyer: edits inside the lawyer\'s tracked change are refused, neighbours are not', async () => {
  const LAWYER = 'mec. Anna Nowak';
  // prawnik (autor Anna) proponuje zmiane w a1-lo, plik zapisany; potem Asystent pracuje na tym pliku ze straznikiem
  const lawyer = await FolioSession.open(fixture('a1-lo'), LAWYER);
  assert.equal(lawyer.propose('10%', '12%').ok, true);
  const lawyerBytes = await lawyer.save();
  const lawyerTracked = revisionsBy(await loadParts(lawyerBytes), LAWYER).length;
  const cases: Array<[string, string, string]> = [
    ['inside lawyer insertion', '12%', '15%'],
    ['spanning from untracked text into the lawyer insertion', 'odkłada 12%', 'odkłada 15%'],
    ['neighbouring text of the same paragraph', 'odkłada', 'wykłada'],
    ['another paragraph', 'Żetony czekają', 'Żetony leżą'],
  ];
  const rows: Record<string, unknown> = {};
  for (const [label, find, replace] of cases) {
    const guarded = await FolioSession.open(lawyerBytes, AI);
    const guardedResult = guarded.propose(find, replace, { refuseCrossAuthor: true });
    const unguarded = await FolioSession.open(lawyerBytes, AI);
    const unguardedResult = unguarded.propose(find, replace);
    const after = await canonOf(await unguarded.save());
    rows[label] = {
      guardedApplied: guardedResult.ok,
      guardedReason: guardedResult.ok ? undefined : guardedResult.reason?.slice(0, 120),
      unguardedApplied: unguardedResult.ok,
      lawyerRevisionsAfterUnguarded: revisionsBy(after.parts, LAWYER).length,
    };
  }
  // zmiana prawnika bez sledzenia (reczna edycja bez znacznikow): zwykly tekst, agent moze go zmienic, hub musi sam wykryc "swiezosc" (PROP-04)
  const direct = await FolioSession.open(fixture('a1-lo'), LAWYER);
  const directBlock = direct.reviewer.snapshot().blocks.find((b) => 'text' in b && b.text.includes('10%'))!;
  const directResult = direct.reviewer.applyDocumentOperations({ version: 1, mode: 'direct', operations: [{ id: 'd1', type: 'replaceInBlock', blockId: directBlock.id, find: '10%', replace: '45%' }] }, { undefinedReferences: 'refuse' });
  const directBytes = await direct.save();
  const afterDirect = await FolioSession.open(directBytes, AI);
  const overDirect = afterDirect.propose('45%', '50%', { refuseCrossAuthor: true });
  record('N4', {
    lawyerTrackedRevisionsInFile: lawyerTracked,
    rows,
    lawyerDirectEditApplied: directResult.applied.length > 0,
    lawyerDirectEditRevisionsInFile: revisionsBy(await loadParts(directBytes), LAWYER).length,
    assistantProposalOverLawyerDirectTextApplied: overDirect.ok,
  });
  assert.ok(lawyerTracked >= 2);
  assert.equal((rows['inside lawyer insertion'] as { guardedApplied: boolean }).guardedApplied, false);
  assert.equal((rows['spanning from untracked text into the lawyer insertion'] as { guardedApplied: boolean }).guardedApplied, false);
  assert.equal((rows['neighbouring text of the same paragraph'] as { guardedApplied: boolean }).guardedApplied, true);
  assert.equal((rows['another paragraph'] as { guardedApplied: boolean }).guardedApplied, true);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N5 tables, nested tables and footnotes survive edits (headless; the in-window part is NOT verified here)', async () => {
  const rows: Record<string, unknown> = {};
  // umowa-lo: tabela + przypis; fx5-lo: tabela zagniezdzona, 2 przypisy, rysunek, pole, hiperlacze, zakladka
  const umowa = await canonOf(fixture('umowa-lo'));
  const fx5 = await canonOf(fixture('fx5-lo'));
  const cases: Array<{ label: string; fixtureName: string; base: typeof umowa; ops: (s: FolioSession) => boolean }> = [
    { label: 'umowa: edit in a table cell', fixtureName: 'umowa-lo', base: umowa, ops: (s) => s.propose('90 dni od odbioru Etapu I', '60 dni od odbioru Etapu I').ok },
    { label: 'umowa: edit in the paragraph carrying the footnote reference', fixtureName: 'umowa-lo', base: umowa, ops: (s) => s.propose('zapłaci karę', 'zapłaci karę umowną').ok },
    { label: 'fx5: edit in a nested table cell', fixtureName: 'fx5-lo', base: fx5, ops: (s) => s.propose('Wewnętrzna A', 'Wewnętrzna Ą').ok },
    { label: 'fx5: edit next to drawing/sym/field/hyperlink paragraphs', fixtureName: 'fx5-lo', base: fx5, ops: (s) => s.propose('liczbą 10%', 'liczbą 11%').ok },
  ];
  for (const c of cases) {
    const session = await FolioSession.open(fixture(c.fixtureName));
    const applied = c.ops(session);
    const reopened = await session.reopen();
    reopened.resolve({ author: AI }, 'reject');
    const rejected = await canonOf(await reopened.save());
    const diff = compareDocument(c.base, rejected);
    const lost = nonTextInventory(c.base.documentXml);
    const lostAfter = nonTextInventory(rejected.documentXml);
    const lostCounts = Object.entries(lost).filter(([k, v]) => (lostAfter[k] ?? 0) < v).length;
    const parts = diffPackages(c.base.parts, rejected.parts);
    // document.xml jest oceniany blokami (diff powyzej); calokorzeniowa kanonizacja nie skleja przebiegow, wiec go pomijamy
    const otherPartsCanonDiff = parts.canonDiff.filter((part) => part !== 'word/document.xml');
    rows[c.label] = { applied, documentCanonicalDiffsAfterReject: diff.nDiffs, inventoryKindsLost: lostCounts, otherPartsCanonDiff, missing: parts.missing };
    assert.equal(applied, true, c.label);
    assert.equal(diff.equal, true, `${c.label}: ${JSON.stringify(diff.diffs[0])}`);
    assert.equal(lostCounts, 0, c.label);
    assert.deepEqual(otherPartsCanonDiff, [], c.label);
  }
  // edycja TRESCI przypisu (osobna historia): zastosowanie i odrzucenie
  const session = await FolioSession.open(fixture('umowa-lo'));
  const footnote = session.reviewer.listStories().find((s) => s.handle.type === 'footnote');
  let footnoteEdit: Record<string, unknown> = { storyFound: !!footnote };
  if (footnote) {
    const snapshot = session.reviewer.snapshotStory(footnote.handle as never);
    const block = snapshot?.blocks.find((b) => 'text' in b && b.text.includes('kara liczona'));
    if (snapshot && block) {
      const result = session.reviewer.applyDocumentOperationsToStory({
        story: footnote.handle as never,
        snapshot,
        undefinedReferences: 'refuse',
        batch: { version: 1, operations: [{ id: 'f1', type: 'replaceInBlock', blockId: block.id, find: 'kara liczona', replace: 'kara naliczana' }] },
      });
      const bytes = await session.save();
      const saved = await canonOf(bytes);
      const footnotesXml = partText(saved.parts, 'word/footnotes.xml');
      footnoteEdit = { storyFound: true, applied: result.applied.length > 0, trackedInFootnotesPart: /<w:(ins|del)\b[^>]*w:author="Asystent"/.test(footnotesXml), saveKind: session.lastSave };
      const re = await FolioSession.open(bytes);
      const reStory = re.reviewer.listStories().find((x) => x.handle.type === 'footnote' && JSON.stringify(x.handle) === JSON.stringify(footnote.handle));
      const reviewed = reStory ? re.reviewer.readReviewedStory({ story: reStory.handle as never, view: 'current-markup' }) : null;
      const mine = (reviewed?.changes ?? []).filter((c) => c.author === AI);
      const byId = reStory ? mine.filter((c) => re.reviewer.rejectChange(c.id)).length : 0;
      const whole = reStory && byId < mine.length ? re.reviewer.resolveReviewedStory({ story: reStory.handle as never, view: 'original' }) : null;
      const restored = await canonOf(await re.save());
      Object.assign(footnoteEdit, {
        footnoteChangesByAssistant: mine.length,
        rejectByIdSucceeded: `${byId}/${mine.length}`,
        wholeStoryResolve: whole,
        footnotesPartCanonicalAfterReject: compareParts(partText(umowa.parts, 'word/footnotes.xml'), partText(restored.parts, 'word/footnotes.xml')).equal,
        assistantRevisionsLeft: revisionsBy(restored.parts, AI).length,
      });
    }
  }
  rows['umowa: edit of the footnote text itself'] = footnoteEdit;
  record('N5', { rows, inWindowEditing: 'NIESPRAWDZONE (R3: Playwright, edycja w komorce i w przypisie okna)' });
});

// ---------------------------------------------------------------------------------------------------------------------
// The package splits the editor props and ref into nested declaration files.
function editorDeclarations() {
  const dir = path.join(ROOT, 'node_modules', '@stll', 'folio-react', 'dist');
  return fs.readdirSync(dir, { recursive: true, encoding: 'utf8' })
    .filter((name) => name.endsWith('.d.ts'))
    .map((name) => fs.readFileSync(path.join(dir, name), 'utf8'))
    .join('\n');
}

test('N6 hiding the built-in accept/reject buttons: what the folio-react source exposes (browser behaviour NOT verified)', () => {
  const typings = editorDeclarations();
  const prop = (name: string) => new RegExp(`\\b${name}\\??:`).test(typings);
  const found = Object.fromEntries(['showReviewControls', 'readOnly', 'reviewDisplayMode', 'customContextMenuItems', 'onCustomContextAction', 'loadDocumentBuffer', 'hasPendingChanges', 'showToolbar'].map((name) => [name, prop(name)]));
  const decisionProps = [...typings.matchAll(/\b(on(?:Accept|Reject)\w*|hide(?:Accept|Reject)\w*|show(?:Accept|Reject)\w*|disable(?:Accept|Reject)\w*)\??:/g)].map((match) => match[1]);
  record('N6', { propsPresent: found, acceptRejectRelatedProps: [...new Set(decisionProps)], browserVerification: 'NIESPRAWDZONE (R3)' });
  assert.equal(found.showReviewControls, true);
  assert.equal(found.customContextMenuItems, true);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N7 selection and undo after loadDocumentBuffer: only the API surface is checked in Node', () => {
  const typings = editorDeclarations();
  const present = { loadDocumentBuffer: /loadDocumentBuffer:/.test(typings), loadDocument: /loadDocument:/.test(typings), hasPendingChanges: /hasPendingChanges:/.test(typings), scrollToParaId: /scrollToParaId/.test(typings), undoOrHistory: /\b(undo|redo)\b/.test(typings) };
  record('N7', { apiPresent: present, selectionAndUndoBehaviour: 'NIESPRAWDZONE (R3: Playwright, zaznaczenie, kursor i Ctrl+Z po loadDocumentBuffer)' });
  assert.equal(present.loadDocumentBuffer, true);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N8 local fonts and wasm: files shipped in the packages and remote URLs referenced from their code (runtime NOT verified)', () => {
  const base = path.join(ROOT, 'node_modules', '@stll');
  const walk = (dir: string, out: string[] = []): string[] => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) walk(full, out);
      else out.push(full);
    }
    return out;
  };
  const fontFiles = walk(path.join(base, 'folio-fonts', 'fonts')).filter((f) => /\.(woff2?|ttf|otf)$/i.test(f));
  const fontBytes = fontFiles.reduce((sum, f) => sum + fs.statSync(f).size, 0);
  const wasm = ['folio-core', 'docx-core'].flatMap((pkg) => walk(path.join(base, pkg)).filter((f) => f.endsWith('.wasm')));
  const IGNORED_HOSTS = /(w3\.org|openxmlformats\.org|schemas\.microsoft\.com|purl\.org|stella:|example\.(com|invalid)|localhost|127\.0\.0\.1|github\.com|opensource\.org|apache\.org|reactjs\.org|react\.dev|mozilla\.org|unicode\.org|ietf\.org|iso\.org|ecma-international\.org|developer\.|npmjs|\.dev\b)/;
  const remote = new Map<string, string[]>();
  for (const pkg of ['folio-core', 'folio-react', 'docx-core', 'folio-fonts']) {
    for (const file of walk(path.join(base, pkg)).filter((f) => /\.(js|mjs|css)$/.test(f))) {
      const text = fs.readFileSync(file, 'utf8');
      for (const match of text.matchAll(/https?:\/\/[A-Za-z0-9.-]+(?:\/[^\s"'`)\\]*)?/g)) {
        if (IGNORED_HOSTS.test(match[0])) continue;
        const host = match[0].replace(/^https?:\/\//, '').split('/')[0];
        remote.set(host, [...(remote.get(host) ?? []), `${pkg}/${path.relative(path.join(base, pkg), file)}`].slice(0, 3));
      }
    }
  }
  const fetchSites: string[] = [];
  for (const pkg of ['folio-core', 'folio-react', 'docx-core']) {
    for (const file of walk(path.join(base, pkg)).filter((f) => /\.js$/.test(f))) {
      const text = fs.readFileSync(file, 'utf8');
      if (/\bfetch\(/.test(text)) fetchSites.push(`${pkg}/${path.relative(path.join(base, pkg), file)}`);
    }
  }
  const fontsCss = fs.readFileSync(path.join(base, 'folio-fonts', 'fonts.css'), 'utf8');
  const cssRemote = [...fontsCss.matchAll(/url\(\s*["']?(https?:[^)"']+)/g)].map((m) => m[1]);
  record('N8', {
    fontFiles: fontFiles.length,
    fontBytes,
    fontFamilies: fs.readdirSync(path.join(base, 'folio-fonts', 'fonts')).length,
    fontsCssRemoteUrls: cssRemote.length,
    wasmFiles: wasm.map((f) => `${path.basename(f)} ${fs.statSync(f).size}`),
    remoteHostsReferencedInCode: Object.fromEntries([...remote.entries()].slice(0, 20)),
    fetchCallSitesInPackages: fetchSites,
    runtimeNetworkLog: 'NIESPRAWDZONE (R3: Playwright z rejestrem sieci, T-28)',
  });
  assert.ok(fontFiles.length > 0);
  assert.equal(cssRemote.length, 0, 'fonts.css references only local files');
  assert.ok(wasm.length >= 2);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N9 a change in a header can be decided individually? (by id vs the whole story)', async () => {
  const session = await FolioSession.open(fixture('umowa-lo'));
  assert.equal(session.propose('nr 7/2026', 'nr 8/2026', { story: 'header' }).ok, true);
  assert.equal(session.propose('egzemplarz próbny', 'egzemplarz roboczy', { story: 'header' }).ok, true);
  // druga osoba (inny autor) zmienia ten sam naglowek: wynik "cala historia" dotknie tez jej zmiany?
  const other = await FolioSession.open(await session.save(), 'Inny Autor');
  assert.equal(other.propose('Umowa syntetyczna', 'Umowa wzorcowa', { story: 'header' }).ok, true);
  const bytes = await other.save();
  const story = (s: FolioSession) => s.reviewer.listStories().find((x) => x.handle.type === 'header' && (s.reviewer.readReviewedStory({ story: x.handle as never, view: 'current-markup' })?.changes.length ?? 0) > 0)!;
  const probe = await FolioSession.open(bytes);
  const handle = story(probe).handle as never;
  const changes = probe.reviewer.readReviewedStory({ story: handle, view: 'current-markup' })!.changes;
  const mine = changes.filter((c) => c.author === AI);
  const byIdRejected = mine.filter((c) => probe.reviewer.rejectChange(c.id)).length;
  const byIdAccepted = mine.filter((c) => probe.reviewer.acceptChange(c.id)).length;
  const getChangesMain = probe.changes().filter((c) => c.author === AI).length;
  const whole = probe.reviewer.resolveReviewedStory({ story: handle, view: 'original' });
  const after = probe.reviewer.readReviewedStory({ story: handle, view: 'current-markup' })?.changes ?? [];
  record('N9', {
    headerChangesTotal: changes.length,
    byAssistant: mine.length,
    byOtherAuthor: changes.length - mine.length,
    rejectByIdSucceeded: `${byIdRejected}/${mine.length}`,
    acceptByIdSucceeded: `${byIdAccepted}/${mine.length}`,
    getChangesCoversHeaders: getChangesMain > 0,
    wholeStoryResolveReturned: whole,
    changesLeftAfterWholeStory: after.length,
    otherAuthorChangesLeftAfterWholeStory: after.filter((c) => c.author !== AI).length,
    conclusion: 'decyzje w naglowku tylko dla calej historii; zmiany innych autorow w tej samej historii sa rozstrzygane razem',
  });
  assert.ok(mine.length > 0);
  assert.equal(byIdRejected, 0, 're-check individual header rejection on every version bump');
  assert.equal(byIdAccepted, 0, 're-check individual header acceptance on every version bump');
  assert.equal(whole, true);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N10 main document part under another name (A32): folio and the old engine', async () => {
  const source = await loadParts(fixture('a1-lo'));
  const files: Record<string, string | Uint8Array> = {};
  for (const [name, bytes] of source) {
    if (name === 'word/document.xml') files['word/glowny.xml'] = bytes;
    else if (name === 'word/_rels/document.xml.rels') files['word/_rels/glowny.xml.rels'] = bytes;
    else if (name === '_rels/.rels') files[name] = partText(source, name).replace('word/document.xml', 'word/glowny.xml');
    else if (name === '[Content_Types].xml') files[name] = partText(source, name).replace('/word/document.xml', '/word/glowny.xml');
    else files[name] = bytes;
  }
  const renamed = await buildPackage(files);
  const row: Record<string, unknown> = {};
  try {
    const session = await FolioSession.open(renamed);
    row.folioOpened = true;
    row.folioBlocks = session.reviewer.snapshot().blocks.length;
    row.folioProposalApplied = session.propose('10%', '20%').ok;
    const out = await loadParts(await session.save());
    const rootRels = partText(out, '_rels/.rels');
    row.folioOutputMainTarget = /Target="([^"]*)"/.exec(rootRels.slice(rootRels.indexOf('officeDocument') - 200))?.[1];
    row.folioOutputHasOldName = out.has('word/glowny.xml');
    row.folioOutputHasStandardName = out.has('word/document.xml');
    row.folioTrackedChangesByAssistantInWholePackage = revisionsBy(out, AI).length;
    row.folioOutputParts = [...out.keys()].sort();
  } catch (error) {
    row.folioOpened = row.folioOpened ?? false;
    row.folioError = String((error as Error).message).slice(0, 160);
  }
  try {
    const model = await parseDocxBuffer(renamed);
    row.oldEngineOpened = true;
    row.oldEngineBlocks = model.blocks.length;
  } catch (error) {
    row.oldEngineOpened = false;
    row.oldEngineError = String((error as Error).message).slice(0, 160);
  }
  record('N10', row);
  assert.ok('folioOpened' in row);
});

// ---------------------------------------------------------------------------------------------------------------------
test('N11 (extra) 3000 paragraphs and 300 foreign changes: one full cycle open -> propose -> save -> reopen -> reject -> save', async () => {
  const original = await canonOf(fixture('p3000-lo'));
  const janRaw = extractRawRevisionElements(original.documentXml, JAN);
  const t0 = performance.now();
  let t = t0;
  const laps: Record<string, number> = {};
  const lap = (name: string) => {
    const now = performance.now();
    laps[name] = Math.round(now - t);
    t = now;
  };
  const session = await FolioSession.open(fixture('p3000-lo'));
  lap('open');
  assert.equal(session.propose('10%', '20%').ok, true);
  lap('propose');
  const bytes = await session.save();
  lap('save');
  const reopened = await FolioSession.open(bytes);
  lap('reopen');
  const decision = reopened.resolve({ author: AI }, 'reject');
  lap('reject');
  const saved = await canonOf(await reopened.save());
  lap('save2');
  const diff = compareDocument(original, saved);
  const janKept = janRaw.filter((element) => saved.documentXml.includes(element)).length;
  record('N11', { totalMs: Math.round(performance.now() - t0), laps, foreignChanges: janRaw.length, janBytesIdentical: `${janKept}/${janRaw.length}`, canonicalDiffs: diff.nDiffs, decision });
  assert.equal(diff.equal, true, JSON.stringify(diff.diffs[0]));
  assert.equal(janRaw.length, 300);
  assert.ok(performance.now() - t0 < 120_000, 'full cycle stays far below two minutes');
});
