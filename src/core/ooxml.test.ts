import { spawnSync } from 'node:child_process';
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {
  exportDocxForClient,
  parseDocxBuffer,
  serializeModelToDocxBuffer,
  stripTrackRevisionsXml,
} from './docx-model';
import { remapAssistantAuthorInDocxZip, scanDocxZipForLeaks } from './export-layer';
import { validateProposeEdit } from './anchor-validator';
import { FolioEngineSession } from './folio-engine-session';
import type { EngineOpenMeta } from './engine-session';
import { buildSampleItContractModel } from './sample-contracts';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

/** The live engine (folio) opened on package bytes, as the hub opens a working copy. */
async function openLive(bytes: Uint8Array): Promise<FolioEngineSession> {
  const meta: EngineOpenMeta = {
    docId: 'ooxml-test', fileName: 'ooxml-test.docx', originalPath: '', workingPath: '', sessionPath: '', originalSha256: '',
    mode: 'review', docRevision: 1, lastCheckpointAt: null,
  };
  return FolioEngineSession.open(bytes, meta);
}

test('OOXML round-trip preserves paragraphs, tables, Track Changes, comments, and opposing counsel author', async () => {
  const original = buildSampleItContractModel();
  const docxBytes = await serializeModelToDocxBuffer(original);
  const parsed = await parseDocxBuffer(docxBytes, { fileName: original.fileName });

  assert.equal(parsed.blocks.length, original.blocks.length);
  const table = parsed.blocks.find((b) => b.kind === 'table');
  assert.ok(table && table.kind === 'table');
  assert.equal(table.rows.length, 4);

  // Opposing counsel author preserved on p_007
  const p7 = parsed.blocks.find((b) => b.kind === 'paragraph' && b.anchorId === 'p_007');
  assert.ok(p7 && p7.kind === 'paragraph');
  assert.ok(
    p7.segments.some(
      (s) => s.type === 'ins' && s.author === 'mec. Anna Nowak (Strona przeciwna)'
    )
  );

  // Comments & threaded replies preserved
  assert.equal(parsed.comments.length, 2);
  assert.equal(parsed.comments[0].replies.length, 1);
});

test('exportDocxForClient (redline) remaps Asystent across ALL OOXML parts while keeping opposing counsel untouched', async () => {
  const model = buildSampleItContractModel();
  const { buffer, assistantLeakCount } = await exportDocxForClient(model, {
    mode: 'redline',
    lawyerAuthor: 'r.pr. Jan Kowalski',
  });

  assert.equal(assistantLeakCount, 0, 'Zero occurrences of Asystent allowed in exported OOXML');

  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await zip.file('word/document.xml')!.async('string');
  const commentsXml = await zip.file('word/comments.xml')!.async('string');
  const footnotesXml = await zip.file('word/footnotes.xml')!.async('string');
  const coreXml = await zip.file('docProps/core.xml')!.async('string');

  // Verify zero leak of Asystent in every part
  for (const xml of [documentXml, commentsXml, footnotesXml, coreXml]) {
    assert.equal(xml.includes('Asystent'), false, 'Found leaked Asystent in exported XML part');
  }

  // Verify remapped author appears
  assert.ok(documentXml.includes('w:author="r.pr. Jan Kowalski"'));
  assert.ok(commentsXml.includes('w:author="r.pr. Jan Kowalski"'));
  assert.ok(commentsXml.includes('w:initials="JK"'));
  assert.ok(footnotesXml.includes('w:author="r.pr. Jan Kowalski"'));
  assert.ok(coreXml.includes('<cp:lastModifiedBy>r.pr. Jan Kowalski</cp:lastModifiedBy>'));

  // Verify opposing counsel remained 100% untouched
  assert.ok(documentXml.includes('w:author="mec. Anna Nowak (Strona przeciwna)"'));
  assert.ok(commentsXml.includes('w:author="mec. Anna Nowak (Strona przeciwna)"'));
});

test('exportDocxForClient (clean) accepts all changes and removes comments', async () => {
  const model = buildSampleItContractModel();
  const { buffer, assistantLeakCount } = await exportDocxForClient(model, {
    mode: 'clean',
    lawyerAuthor: 'r.pr. Jan Kowalski',
  });

  assert.equal(assistantLeakCount, 0);

  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await zip.file('word/document.xml')!.async('string');
  assert.equal(documentXml.includes('<w:ins '), false);
  assert.equal(documentXml.includes('<w:del '), false);
  assert.equal(zip.file('word/comments.xml'), null);
});

test('in-place OOXML patching keeps untouched ZIP parts and paragraphs byte-for-byte intact', async () => {
  const initialModel = buildSampleItContractModel();
  const rawBaseBytes = await serializeModelToDocxBuffer(initialModel);

  // Inject custom theme & custom style marker into base ZIP to prove untouched parts survive byte-for-byte
  const baseZip = await JSZip.loadAsync(rawBaseBytes);
  const customThemeContent = '<?xml version="1.0" encoding="UTF-8"?><a:theme name="KancelariaTheme2026"/>';
  baseZip.file('word/theme/theme1.xml', customThemeContent);
  const baseWithTheme = await baseZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const baseDocXmlBefore = await baseZip.file('word/document.xml')!.async('string');

  // 1. Open and save with ZERO edits -> word/document.xml & word/theme/theme1.xml unchanged
  const parsedNoEdit = await parseDocxBuffer(baseWithTheme, { fileName: initialModel.fileName });
  const savedNoEdit = await serializeModelToDocxBuffer(parsedNoEdit, baseWithTheme);
  const zipNoEdit = await JSZip.loadAsync(savedNoEdit);
  assert.equal(await zipNoEdit.file('word/document.xml')!.async('string'), baseDocXmlBefore);
  assert.equal(await zipNoEdit.file('word/theme/theme1.xml')!.async('string'), customThemeContent);

  // 2. Apply ONE tracked edit in p_014 -> ONLY p_014 updates; theme & styles stay byte-for-byte identical
  const session = await openLive(baseWithTheme);
  const val = validateProposeEdit(session.projection, {
    docId: session.projection.docId,
    anchorId: 'p_014',
    oldText: 'sąd właściwy dla siedziby Zamawiającego',
    newText: 'sąd właściwy miejscowo według k.p.c.',
    reason: 'Wyrównanie właściwości sądu',
  });
  assert.equal(val.ok, true);
  if (!val.ok) return;
  assert.equal((await session.proposeEdit(val.command)).status, 'applied');

  const savedPatched = await session.serialize();
  const zipPatched = await JSZip.loadAsync(savedPatched);
  assert.equal(await zipPatched.file('word/theme/theme1.xml')!.async('string'), customThemeContent);
  assert.equal(
    await zipPatched.file('word/styles.xml')!.async('string'),
    await baseZip.file('word/styles.xml')!.async('string')
  );
  const patchedDocXml = await zipPatched.file('word/document.xml')!.async('string');
  // folio replaces only the words that differ; the paragraph reads as proposed and the change is the assistant's.
  assert.match(patchedDocXml, /<w:ins [^>]*w:author="Asystent"/);
  const patchedParagraph = (await session.snapshot('Autor Testowy')).anchors.find((a) => a.anchorId === 'p_014');
  assert.ok(patchedParagraph?.visibleText.includes('sąd właściwy miejscowo według k.p.c.'), patchedParagraph?.visibleText);
  // Opposing counsel Track Change in p_007 remained untouched
  assert.ok(patchedDocXml.includes('w:author="mec. Anna Nowak (Strona przeciwna)"'));
});

test('full-package export scrubs people.xml, commentsExtended, app.xml, customXml, w:rsid*, rounds ONLY Asystent w:date to minute, and passes universal ZIP leak audit', async () => {
  const model = buildSampleItContractModel();
  const baseBytes = await serializeModelToDocxBuffer(model);

  // Enrich base ZIP with MS Word extended comment parts, customXml, and w:rsid attributes
  const zip = await JSZip.loadAsync(baseBytes);
  zip.file(
    'word/commentsExtended.xml',
    '<?xml version="1.0" encoding="UTF-8"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="1A2B" w15:author="Asystent" w15:done="0"/></w15:commentsEx>'
  );
  zip.file(
    'customXml/item1.xml',
    '<?xml version="1.0" encoding="UTF-8"?><meta><editor>Asystent</editor></meta>'
  );
  const enrichedBase = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const parsed = await parseDocxBuffer(enrichedBase, { fileName: model.fileName });

  const exported = await exportDocxForClient(parsed, {
    mode: 'redline',
    lawyerAuthor: 'r.pr. Jan Kowalski',
    baseZipBytes: enrichedBase,
    forbiddenLeakTokens: ['Asystent', 'workspace-samples', 'claude-'],
  });

  assert.equal(exported.assistantLeakCount, 0);
  assert.equal(exported.leakAudit.passed, true);
  assert.ok(exported.leakAudit.scannedFiles >= 10);
  assert.ok(exported.rsidStrippedCount >= 2, 'Expected w:rsid* attributes and <w:rsids> stripped');
  assert.match(exported.exportDateMinute, /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:00Z$/);

  const outZip = await JSZip.loadAsync(exported.buffer);
  const peopleXml = await outZip.file('word/people.xml')!.async('string');
  const appXml = await outZip.file('docProps/app.xml')!.async('string');
  const commentsExXml = await outZip.file('word/commentsExtended.xml')!.async('string');
  const customXml = await outZip.file('customXml/item1.xml')!.async('string');
  const settingsXml = await outZip.file('word/settings.xml')!.async('string');
  const docXml = await outZip.file('word/document.xml')!.async('string');

  assert.ok(peopleXml.includes('w15:author="r.pr. Jan Kowalski"'));
  assert.equal(peopleXml.includes('Asystent'), false);
  assert.equal(appXml.includes('Asystent'), false);
  assert.equal(commentsExXml.includes('Asystent'), false);
  assert.equal(customXml.includes('Asystent'), false);

  // w:rsid* and <w:rsids> completely stripped
  assert.equal(/w:rsid/i.test(docXml), false);
  assert.equal(/w:rsid/i.test(settingsXml), false);

  // Asystent w:date normalized to export minute; opposing counsel w:date stays untouched
  assert.ok(docXml.includes(`w:date="${exported.exportDateMinute}"`));
  assert.ok(docXml.includes('w:date="2026-11-26T14:40:00.000Z"'));

  // Double-check universal ZIP scanner explicitly detects leaks if injected
  const universalScan = await scanDocxZipForLeaks(exported.buffer, ['Asystent', 'claude-']);
  assert.equal(universalScan.passed, true);
});

test('P2 export removes <w:rsid> from word/styles.xml in redline and clean while keeping foreign rsid bytes', async () => {
  const model = buildSampleItContractModel();
  const baseBytes = await serializeModelToDocxBuffer(model);
  const lawyer = 'r.pr. Jan Kowalski';
  const anna = 'mec. Anna Nowak (Strona przeciwna)';
  const foreignIns = `<w:ins w:id="7001" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidR="CCCC1111"><w:r w:rsidR="CCCC2222"><w:t>Cudza wstawka</w:t></w:r></w:ins>`;

  const withStylesRsids = async (includeForeign: boolean) => {
    const zip = await JSZip.loadAsync(baseBytes);
    const stylesXml = await zip.file('word/styles.xml')!.async('string');
    const enrichedStyles = stylesXml.replace(
      /(<w:styles\b[^>]*>)/,
      '$1<w:rsid w:val="00112233"/><w:rsid w:val="00445566"/>',
    );
    assert.ok(enrichedStyles.includes('<w:rsid w:val="00112233"/>'));
    assert.ok(enrichedStyles.includes('<w:rsid w:val="00445566"/>'));
    zip.file('word/styles.xml', enrichedStyles);
    if (includeForeign) {
      const docXml = await zip.file('word/document.xml')!.async('string');
      const withForeign = docXml.replace('</w:p>', `${foreignIns}</w:p>`);
      assert.ok(withForeign.includes(foreignIns));
      zip.file('word/document.xml', withForeign);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };
  const parse = (bytes: Uint8Array) => parseDocxBuffer(bytes, { fileName: model.fileName });
  const assertWellFormed = async (bytes: Uint8Array, label: string) => {
    const zip = await JSZip.loadAsync(bytes);
    for (const entry of Object.values(zip.files)) {
      if (entry.dir || !/\.(?:xml|rels)$/i.test(entry.name)) continue;
      const check = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input: await entry.async('nodebuffer') });
      assert.equal(check.status, 0, `${label} / ${entry.name}: ${check.stderr}`);
    }
  };

  const baselineRedline = await exportDocxForClient(await parse(baseBytes), {
    mode: 'redline',
    lawyerAuthor: lawyer,
    baseZipBytes: baseBytes,
  });
  const redlineBase = await withStylesRsids(true);
  const redline = await exportDocxForClient(await parse(redlineBase), {
    mode: 'redline',
    lawyerAuthor: lawyer,
    baseZipBytes: redlineBase,
  });
  assert.equal(redline.rsidStrippedCount, baselineRedline.rsidStrippedCount + 2);
  const redlineZip = await JSZip.loadAsync(redline.buffer);
  assert.equal(/w:rsid/i.test(await redlineZip.file('word/styles.xml')!.async('string')), false);
  const redlineDoc = await redlineZip.file('word/document.xml')!.async('string');
  assert.ok(redlineDoc.includes(foreignIns), 'foreign tracked change with its w:rsid* must stay byte-identical');
  assert.equal(redline.assistantLeakCount, 0);
  await assertWellFormed(redline.buffer, 'redline');

  const baselineClean = await exportDocxForClient(await parse(baseBytes), {
    mode: 'clean',
    lawyerAuthor: lawyer,
    baseZipBytes: baseBytes,
  });
  const cleanBase = await withStylesRsids(false);
  const clean = await exportDocxForClient(await parse(cleanBase), {
    mode: 'clean',
    lawyerAuthor: lawyer,
    baseZipBytes: cleanBase,
  });
  assert.equal(clean.rsidStrippedCount, baselineClean.rsidStrippedCount + 2);
  const cleanZip = await JSZip.loadAsync(clean.buffer);
  assert.equal(/w:rsid/i.test(await cleanZip.file('word/styles.xml')!.async('string')), false);
  assert.equal(clean.assistantLeakCount, 0);
  await assertWellFormed(clean.buffer, 'clean');
});


test('F4 nested text boxes never become anchors or break XML when body and table paragraphs are edited', async () => {
  const box = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>pole nowsze</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>pole starsze</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>';
  const before = '<w:p w:rsidR="11111111"><w:r><w:t>Przed</w:t></w:r></w:p>';
  const middle = `<w:p><w:r><w:t>Środek</w:t>${box}<w:t> dalej</w:t></w:r></w:p>`;
  const after = '<w:p><w:r><w:t>Za polem</w:t></w:r></w:p>';
  const table = `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Komórka</w:t>${box}</w:r></w:p></w:tc></w:tr></w:tbl>`;
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${before}${middle}${after}${table}<w:p/></w:body></w:document>`);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array' });
  const targets = [
    ['p_001', 'Przed', before], ['p_002', 'Środek dalej', middle],
    ['p_003', 'Za polem', after], ['tbl_0.r_0.c_0.p_0', 'Komórka', table],
  ] as const;
  for (const [anchorId, oldText, changedFragment] of targets) {
    const session = await openLive(bytes);
    const validation = validateProposeEdit(session.projection, {
      docId: session.projection.docId, anchorId, oldText, newText: 'Zmieniony tekst', reason: 'Próba testowa',
    });
    if (!validation.ok) assert.fail(`${anchorId}: ${validation.reason}`);
    const proposed = await session.proposeEdit(validation.command);
    assert.equal(proposed.status, 'applied', `${anchorId}: ${JSON.stringify(proposed)}`);
    const saved = await JSZip.loadAsync(await session.serialize());
    for (const file of Object.values(saved.files)) {
      if (!file.dir && /\.(xml|rels)$/i.test(file.name)) {
        const input = await file.async('nodebuffer');
        const result = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input });
        assert.equal(result.status, 0, `${anchorId} / ${file.name}: ${result.stderr}`);
      }
    }
    // folio gives every paragraph (also inside a text box) a w14:paraId; apart from that the foreign markup stays as it was.
    const xml = (await saved.file('word/document.xml')!.async('string')).replace(/ w14:paraId="[0-9A-F]+"/gi, '');
    for (const text of ['pole nowsze', 'pole starsze']) {
      assert.equal(xml.split(`<w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent>`).length, 3, `${anchorId}: ${text}`);
    }
    for (const fragment of [before, after, '<w:p/>']) {
      if (fragment !== changedFragment) assert.ok(xml.includes(fragment), anchorId);
    }
    const snapshot = await session.snapshot('Autor Testowy');
    assert.deepEqual(snapshot.anchors.map((a) => a.anchorId), [...targets.map(([id]) => id), 'p_004']);
    for (const [id, original] of targets) {
      assert.equal(snapshot.anchors.find((a) => a.anchorId === id)?.visibleText, id === anchorId ? 'Zmieniony tekst' : original, `${anchorId} / ${id}`);
    }
  }
});

test('F12 clean export accepts revision text and clears comment references in every XML part', async () => {
  const zip = await JSZip.loadAsync(await serializeModelToDocxBuffer(buildSampleItContractModel()));
  const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const revisions = '<w:p><w:commentRangeStart w:id="1"/><w:del w:author="Asystent"><w:r><w:delText>Usunięto</w:delText></w:r></w:del><w:ins w:author="Asystent"><w:r><w:t>Zachowano</w:t></w:r></w:ins><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>';
  const parts = {
    'word/footnotes.xml': `<w:footnotes ${namespace}><w:footnote w:id="1">${revisions}</w:footnote></w:footnotes>`,
    'word/endnotes.xml': `<w:endnotes ${namespace}><w:endnote w:id="1">${revisions}</w:endnote></w:endnotes>`,
    'word/glossary/document.xml': `<w:glossaryDocument ${namespace}>${revisions}</w:glossaryDocument>`,
  };
  for (const [file, xml] of Object.entries(parts)) zip.file(file, xml);
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const model = await parseDocxBuffer(bytes);
  const { buffer } = await exportDocxForClient(model, { mode: 'clean', lawyerAuthor: 'Autor Testowy', baseZipBytes: bytes });
  const cleaned = await JSZip.loadAsync(buffer);
  for (const entry of Object.values(cleaned.files)) {
    if (entry.dir || !/\.(?:xml|rels)$/.test(entry.name)) continue;
    const xml = await entry.async('string');
    assert.doesNotMatch(xml, /<w(?:15|16cid|16cex)?:(?:ins|del|comment\w*)\b/, entry.name);
    assert.doesNotMatch(xml, /(?:Target|PartName)="[^"]*comments[^"]*"/i, entry.name);
    if (entry.name in parts) {
      assert.match(xml, /<w:t>Zachowano<\/w:t>/, entry.name);
      assert.doesNotMatch(xml, /Usunięto/, entry.name);
    }
  }
});

test('F15 client names containing replacement syntax reach all XML fields literally', async () => {
  const zip = await JSZip.loadAsync(await serializeModelToDocxBuffer(buildSampleItContractModel()));
  zip.file('customXml/item1.xml', '<editor>Asystent</editor>');
  zip.file('docProps/custom.xml', '<Properties><editor>Asystent</editor></Properties>');
  const base = await zip.generateAsync({ type: 'uint8array' });
  const model = await parseDocxBuffer(base);
  for (const [lawyerAuthor, escapedName, escapedInitials] of [
    ['Mec. $& $1 <Żółć>', 'Mec. $&amp; $1 &lt;Żółć&gt;', '$&lt;'],
    ['$Anna &Nowak', '$Anna &amp;Nowak', '$&amp;'],
  ]) {
    const { buffer, leakAudit } = await exportDocxForClient(model, { mode: 'redline', lawyerAuthor, baseZipBytes: base });
    assert.equal(leakAudit.passed, true);
    assert.equal((await parseDocxBuffer(buffer)).metadata.lastModifiedBy, lawyerAuthor);
    const exported = await JSZip.loadAsync(buffer);
    for (const part of ['word/document.xml', 'word/comments.xml', 'word/people.xml', 'docProps/core.xml', 'docProps/custom.xml', 'customXml/item1.xml']) {
      const xml = await exported.file(part)!.async('string');
      assert.ok(xml.includes(escapedName), part);
      assert.equal(spawnSync('xmllint', ['--nonet', '--noout', '-'], { input: xml }).status, 0, part);
      if (part === 'word/comments.xml') assert.ok(xml.includes(`w:initials="${escapedInitials}"`));
    }
  }
});

test('F19b clean serialization blocks unresolved custom XML deletions', async () => {
  const zip = new JSZip();
  const deletion = '<w:customXmlDelRangeStart w:id="1" w:author="Anna Nowak"/><w:p/><w:customXmlDelRangeEnd w:id="1"/>';
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${deletion}</w:body></w:document>`);
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const model = await parseDocxBuffer(bytes);
  await assert.rejects(() => exportDocxForClient(model, { mode: 'clean', lawyerAuthor: 'Anna Nowak', baseZipBytes: bytes }), {
    message: 'Zmiana w miejscu Treść główna (usunięta kontrolka treści) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.',
  });
});

test('K5 a new lastModifiedBy Asystent is an author leak even when the title already says Asystent', async () => {
  const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const core = (title: string, modifiedBy: string) =>
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    `<dc:title>${title}</dc:title><dc:creator>Jan Kowalski</dc:creator><cp:lastModifiedBy>${modifiedBy}</cp:lastModifiedBy></cp:coreProperties>`;
  const pack = async (coreXml: string, extra: Record<string, string> = {}) => {
    const zip = new JSZip();
    zip.file('docProps/core.xml', coreXml);
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${W_NS}><w:body><w:p><w:r><w:t>Treść</w:t></w:r></w:p></w:body></w:document>`);
    for (const [name, xml] of Object.entries(extra)) zip.file(name, xml);
    return zip.generateAsync({ type: 'uint8array' });
  };
  const original = await pack(core('Asystent', 'Jan Kowalski'));
  const exported = await pack(core('Asystent', 'Asystent'));
  const audit = await scanDocxZipForLeaks(exported, ['Asystent'], original, 'Asystent');
  assert.equal(audit.passed, false);
  assert.equal(audit.leaks.some((leak) => leak.file === 'docProps/core.xml' && leak.positionClass === 'author'), true);

  const userOriginal = await pack(core('Umowa', 'Jan Kowalski'));
  const userExported = await pack(core('Umowa', 'Jan Kowalski'), {
    'word/people.xml': '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="Jan"><w15:presenceInfo w15:userId="Asystent"/></w15:person></w15:people>',
  });
  const userAudit = await scanDocxZipForLeaks(userExported, ['Asystent'], userOriginal, 'Asystent');
  assert.equal(userAudit.leaks.some((leak) => leak.positionClass === 'author'), true);
});

test('L4 a bookmark name is a metadata leak even when split runs already join to the same token', async () => {
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const split = '<w:p><w:r><w:t>gpt</w:t></w:r><w:r><w:t>-4</w:t></w:r></w:p>';
  const marked = '<w:p><w:bookmarkStart w:id="1" w:name="gpt-4"/><w:r><w:t>gpt</w:t></w:r><w:r><w:t>-4</w:t></w:r></w:p>';
  const pack = async (body: string) => {
    const zip = new JSZip();
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
    return zip.generateAsync({ type: 'uint8array' });
  };
  const audit = await scanDocxZipForLeaks(await pack(marked), ['gpt-4'], await pack(split));
  const metadata = audit.leaks.find((leak) => leak.positionClass === 'metadata');
  assert.equal(metadata?.addedOccurrences, 1);
  assert.equal(audit.leaks.some((leak) => leak.positionClass === 'text'), false);
});

test('L7 creator fields that carry attributes are remapped without losing the attributes', async () => {
  const zip = await JSZip.loadAsync(await serializeModelToDocxBuffer(buildSampleItContractModel()));
  zip.file('docProps/core.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    '<dc:creator xml:lang="pl">Asystent</dc:creator><cp:lastModifiedBy xml:lang="en">Asystent</cp:lastModifiedBy></cp:coreProperties>');
  const base = await zip.generateAsync({ type: 'uint8array' });
  const model = await parseDocxBuffer(base);
  const { buffer } = await exportDocxForClient(model, { mode: 'redline', lawyerAuthor: 'Anna Nowak', baseZipBytes: base });
  const core = await (await JSZip.loadAsync(buffer)).file('docProps/core.xml')!.async('string');
  assert.match(core, /<dc:creator xml:lang="pl">Anna Nowak<\/dc:creator>/);
  assert.match(core, /<cp:lastModifiedBy xml:lang="en">Anna Nowak<\/cp:lastModifiedBy>/);
});

test('M4 range-start authors named Asystent are remapped and a leftover author is a leak', async () => {
  const tags = [
    'customXmlInsRangeStart', 'customXmlDelRangeStart', 'customXmlMoveFromRangeStart', 'customXmlMoveToRangeStart',
    'moveFromRangeStart', 'moveToRangeStart',
  ];
  const markers = tags.map((tag, index) =>
    `<w:${tag} w:id="${index}" w:author="Asystent" w:date="2026-03-15T10:07:45Z"/>`).join('');
  const zip = new JSZip();
  zip.file('word/document.xml',
    '<?xml version="1.0" encoding="UTF-8"?>' +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${markers}<w:r><w:t>Treść</w:t></w:r></w:p></w:body></w:document>`);
  const original = await zip.generateAsync({ type: 'uint8array' });
  const minute = '2026-06-01T12:00:00Z';
  const remapped = await remapAssistantAuthorInDocxZip(original, 'Asystent', 'Anna Nowak', { exportDateMinute: minute });
  const xml = await (await JSZip.loadAsync(remapped.buffer)).file('word/document.xml')!.async('string');
  assert.equal(xml.includes('Asystent'), false);
  assert.equal(xml.split('w:author="Anna Nowak"').length - 1, tags.length);
  assert.equal(xml.split(`w:date="${minute}"`).length - 1, tags.length);
  assert.equal(remapped.leakAudit.passed, true);
  const leftover = await scanDocxZipForLeaks(original, ['Asystent'], original, 'Asystent');
  assert.equal(leftover.passed, false);
  assert.equal(leftover.leaks.some((leak) => leak.file === 'word/document.xml' && leak.positionClass === 'author'), true);
});

test('M6 a self-closing creator does not hide the following creator', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml',
    '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Treść</w:t></w:r></w:p></w:body></w:document>');
  zip.file('docProps/core.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    '<dc:creator/><dc:creator xml:lang="pl">Asystent</dc:creator>' +
    '<cp:lastModifiedBy xml:lang="pl">&#65;systent</cp:lastModifiedBy></cp:coreProperties>');
  const original = await zip.generateAsync({ type: 'uint8array' });
  const remapped = await remapAssistantAuthorInDocxZip(original, 'Asystent', 'Anna Nowak');
  const core = await (await JSZip.loadAsync(remapped.buffer)).file('docProps/core.xml')!.async('string');
  assert.equal(core.includes('>Asystent<'), false);
  assert.equal(core.includes('&#65;systent'), false);
  assert.equal(core.split('Anna Nowak').length - 1, 2);
  assert.match(core, /<dc:creator\/>/);
  assert.match(core, /<dc:creator xml:lang="pl">Anna Nowak<\/dc:creator>/);
});

test('N6 rounds a single-quoted date on a remapped assistant element', async () => {
  const minute = '2026-06-01T12:00:00Z';
  const zip = new JSZip();
  zip.file('word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>' +
    `<w:customXmlDelRangeStart w:id="1" w:author="Asystent" w:date='2026-03-15T10:07:45Z'/>` +
    '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:r><w:t>T</w:t></w:r></w:sdtContent></w:sdt>' +
    '<w:customXmlDelRangeEnd w:id="1"/></w:p></w:body></w:document>');
  const original = await zip.generateAsync({ type: 'uint8array' });
  const remapped = await remapAssistantAuthorInDocxZip(original, 'Asystent', 'r.pr. Jan Kowalski', { exportDateMinute: minute });
  const xml = await (await JSZip.loadAsync(remapped.buffer)).file('word/document.xml')!.async('string');
  assert.equal(xml.includes('Asystent'), false);
  assert.equal(xml.includes('10:07:45Z'), false);
  assert.ok(xml.includes(`w:date="${minute}"`));
});

test('TC-01 stripTrackRevisionsXml strips self-closing, expanded, and attribute variants without orphan tags', () => {
  const wrap = (inner: string) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}<w:defaultTabStop w:val="708"/></w:settings>`;
  for (const variant of [
    '<w:trackRevisions/>',
    '<w:trackRevisions />',
    '<w:trackRevisions></w:trackRevisions>',
    '<w:trackRevisions w:val="1"/>',
    '<w:trackRevisions w:val="true"></w:trackRevisions>',
    "<w:trackRevisions w:val='0' ></w:trackRevisions>",
  ]) {
    const out = stripTrackRevisionsXml(wrap(variant));
    assert.equal(out.includes('trackRevisions'), false, `variant ${variant} should be completely removed, got: ${out}`);
    assert.ok(out.includes('<w:defaultTabStop w:val="708"/>'), `sibling elements must survive for ${variant}`);
  }
});
