import { combinedWarningFixture, withFixedBodyEdge } from '../../tests/helpers/pdf-warning-fixture';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import {
  exportCleanDocxToPdf,
  formatOverlapWarning,
  verifyPdfExport,
} from './export-pdf';
import { extractPdfPages } from './pdf-text-extract';

const WORD_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/word');
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';

const readWordFixture = (name: string) => fs.readFile(path.join(WORD_FIXTURES, name));
const readEdytorFixture = (name: string) => fs.readFile(path.join(EDYTOR_FIXTURES, name));

async function editZipXml(
  bytes: Uint8Array | Buffer,
  partName: string,
  transform: (xml: string) => string,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const entry = zip.file(partName);
  assert.ok(entry, `${partName} missing`);
  const before = await entry.async('string');
  const after = transform(before);
  assert.notEqual(after, before, `transform must modify ${partName}`);
  zip.file(partName, after);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/**
 * Mutates a folio-generated PDF by dropping the N-th text block (`BT ... ET`) whose decoded
 * content stream contains any of the target phrases, or simply dropping specific `BT ... ET`
 * blocks from page 1's FlateDecode content stream, producing a structurally valid PDF that is
 * genuinely missing paragraph text.
 */
function mutatePdfDropTextBlocks(pdfBytes: Uint8Array, dropBlockPredicate: (blockIndex: number) => boolean): Uint8Array {
  const buf = Buffer.from(pdfBytes);
  const latin1 = buf.toString('latin1');
  // Find the first Page object and its /Contents object reference.
  const pageMatch = latin1.match(/\/Type\s*\/Page\b(?!s)[\s\S]*?\/Contents\s+(\d+)\s+0\s+R/);
  assert.ok(pageMatch, 'Expected at least one /Type /Page with /Contents ref');
  const contentObjNum = Number(pageMatch[1]);
  const objHeaderRe = new RegExp(`(?:^|\\r?\\n)${contentObjNum}\\s+0\\s+obj\\b`);
  const headerMatch = objHeaderRe.exec(latin1);
  assert.ok(headerMatch, `Content object ${contentObjNum} not found`);

  const objStart = headerMatch.index + (headerMatch[0].startsWith('\n') ? 1 : headerMatch[0].startsWith('\r\n') ? 2 : 0);
  const objEnd = latin1.indexOf('endobj', objStart) + 'endobj'.length;
  const objChunk = buf.subarray(objStart, objEnd);
  const objLatin1 = objChunk.toString('latin1');

  const streamKeywordIdx = objLatin1.indexOf('stream');
  assert.ok(streamKeywordIdx !== -1, 'stream keyword not found in page content object');
  let rawStart = streamKeywordIdx + 'stream'.length;
  if (objChunk[rawStart] === 0x0d && objChunk[rawStart + 1] === 0x0a) rawStart += 2;
  else if (objChunk[rawStart] === 0x0a || objChunk[rawStart] === 0x0d) rawStart += 1;
  const endstreamIdx = objChunk.indexOf(Buffer.from('endstream'), rawStart);
  assert.ok(endstreamIdx !== -1, 'endstream not found');

  let compressed = objChunk.subarray(rawStart, endstreamIdx);
  while (compressed.length > 0 && (compressed[compressed.length - 1] === 0x0a || compressed[compressed.length - 1] === 0x0d)) {
    compressed = compressed.subarray(0, compressed.length - 1);
  }
  const inflated = zlib.inflateSync(compressed).toString('latin1');

  let blockIdx = 0;
  let dropped = 0;
  const mutatedContent = inflated.replace(/BT\r?\n[\s\S]*?ET/g, (block) => {
    const idx = blockIdx++;
    if (dropBlockPredicate(idx)) {
      dropped += 1;
      return '';
    }
    return block;
  });
  assert.ok(dropped > 0, 'Mutation must drop at least one BT..ET text block');

  const recompressed = zlib.deflateSync(Buffer.from(mutatedContent, 'latin1'));
  const newObj = Buffer.concat([
    Buffer.from(`${contentObjNum} 0 obj\n<</Filter /FlateDecode /Length ${recompressed.length}>>\nstream\n`, 'latin1'),
    recompressed,
    Buffer.from('\nendstream\nendobj', 'latin1'),
  ]);

  return new Uint8Array(Buffer.concat([buf.subarray(0, objStart), newObj, buf.subarray(objEnd)]));
}

// Rendering order and the number of font runs per block vary between PDF writers.
function withoutTextBlock(bytes: Uint8Array, phrase: string): Uint8Array {
  assert.ok(extractPdfPages(bytes).pages[0].text.includes(phrase));
  for (let block = 0; ; block += 1) {
    // mutatePdfDropTextBlocks asserts that the requested block exists.
    const candidate = mutatePdfDropTextBlocks(bytes, (index) => index === block);
    if (!extractPdfPages(candidate).pages[0].text.includes(phrase)) return candidate;
  }
}

test('R6c-C1 umowa-lo.docx exports to PDF cleanly: all 3 guards pass, header/footer/footnote/Polish chars verified', async () => {
  const docx = await readEdytorFixture('umowa-lo.docx');
  const res = await exportCleanDocxToPdf(new Uint8Array(docx), { timestamp: FIXED_TIMESTAMP });

  assert.equal(res.ok, true);
  assert.equal(res.pageCount, 1);
  assert.deepEqual(res.warnings, []);
  assert.deepEqual(res.unencodable, []);
  assert.deepEqual(res.unsupported, []);
  assert.deepEqual(res.overlapPages, []);
  assert.equal(Buffer.from(res.bytes.subarray(0, 5)).toString('ascii'), '%PDF-');

  const extracted = extractPdfPages(res.bytes);
  assert.equal(extracted.pageCount, 1);
  const fullText = extracted.pages.map((p) => p.text).join('\n');
  assert.match(fullText, /Umowa syntetyczna nr 7\/2026/);
  assert.match(fullText, /Strona 1 — poufne/);
  assert.match(fullText, /Przypis syntetyczny: kara liczona od wynagrodzenia netto/);
  for (const ch of ['ą', 'ć', 'ę', 'ł', 'ń', 'ó', 'ś', 'ź', 'ż', 'Ł', 'Ś']) {
    assert.ok(fullText.includes(ch), `Missing Polish char ${ch}`);
  }
});

test('R6c-C2 wzor-umowy-liceum.docx (15 pages, numbering prefixes, tabs, split paragraphs) passes all 3 guards with 0 warnings', async () => {
  const docx = await readWordFixture('wzor-umowy-liceum.docx');
  const res = await exportCleanDocxToPdf(new Uint8Array(docx), { timestamp: FIXED_TIMESTAMP });

  assert.equal(res.ok, true);
  assert.equal(res.pageCount, 15);
  assert.deepEqual(res.warnings, []);
  assert.deepEqual(res.unencodable, []);
  assert.deepEqual(res.overlapPages, []);
});

test('R6c-C3 regulamin-pracy-kprm.docx (32 pages, 4 footnotes) triggers Guard 2 unencodable warning with exact sentence, then succeeds with bound warningFingerprint', async () => {
  const docx = await readWordFixture('regulamin-pracy-kprm.docx');
  const refused = await exportCleanDocxToPdf(new Uint8Array(docx), { timestamp: FIXED_TIMESTAMP });

  assert.equal(refused.ok, false);
  assert.equal(refused.code, 'glyph_warnings');
  assert.equal(refused.requiresGlyphConfirmation, true);
  assert.equal(refused.requiresLayoutConfirmation, false);
  assert.ok(typeof refused.warningFingerprint === 'string' && refused.warningFingerprint.length === 64);
  const expectedGlyphSentence =
    'Ostrzeżenie: czcionki PDF nie obsługują znaku U+F02A (w PDF zostanie zastąpiony symbolem zastępczym). Potwierdź zapis mimo to, aby utworzyć plik PDF.';
  assert.equal(refused.glyphWarning, expectedGlyphSentence);
  assert.equal(refused.reason, expectedGlyphSentence);

  // Wrong / stale fingerprint must be refused!
  const stale = await exportCleanDocxToPdf(new Uint8Array(docx), {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: '0'.repeat(64),
  });
  assert.equal(stale.ok, false);
  assert.equal(stale.code, 'stale_warning_confirmation');
  assert.equal(
    stale.reason,
    'Ostrzeżenia eksportu PDF zmieniły się po potwierdzeniu. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  );

  // Exact matching fingerprint succeeds
  const accepted = await exportCleanDocxToPdf(new Uint8Array(docx), {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: refused.warningFingerprint,
  });
  assert.equal(accepted.ok, true);
  assert.equal(accepted.pageCount, 32);
  assert.deepEqual(accepted.overlapPages, []);
  assert.deepEqual(accepted.warnings, [expectedGlyphSentence]);
});

test('R6c-C4 the original ARiMR form reflows around the footer and preserves the summation sign', async () => {
  const docx = await readWordFixture('formularz-ofertowy-arimr.docx');
  const clean = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(clean.ok, true);
  assert.deepEqual(clean.overlapPages, []);
  assert.ok(extractPdfPages(clean.bytes).pages.some((page) => page.text.includes('∑')));
});

test('R6c-C4 modified ARiMR form triggers BOTH Guard 2 (ა) and Guard 3 (footer overlap on pages 1, 3, 4, 5, 6) with exact sentences; bound confirmation token required', async () => {
  const docx = await combinedWarningFixture();
  const expectedGlyphSentence =
    'Ostrzeżenie: czcionki PDF nie obsługują znaku „ა” (U+10D0) (w PDF zostanie zastąpiony symbolem zastępczym). Potwierdź zapis mimo to, aby utworzyć plik PDF.';
  const expectedLayoutSentence =
    'Ostrzeżenie: stopka nachodzi na treść dokumentu na stronach: 1, 3, 4, 5, 6. Potwierdź zapis mimo to, aby utworzyć plik PDF.';

  // Without confirmation token -> refused with both warnings and a bound fingerprint
  const bothRefused = await exportCleanDocxToPdf(new Uint8Array(docx), { timestamp: FIXED_TIMESTAMP });
  assert.equal(bothRefused.ok, false);
  assert.equal(bothRefused.code, 'export_warnings');
  assert.equal(bothRefused.requiresGlyphConfirmation, true);
  assert.equal(bothRefused.requiresLayoutConfirmation, true);
  assert.equal(bothRefused.glyphWarning, expectedGlyphSentence);
  assert.equal(bothRefused.layoutWarning, expectedLayoutSentence);
  assert.deepEqual(bothRefused.overlapPages, [1, 3, 4, 5, 6]);
  assert.equal(bothRefused.reason, `${expectedGlyphSentence} ${expectedLayoutSentence}`);
  assert.ok(typeof bothRefused.warningFingerprint === 'string' && bothRefused.warningFingerprint.length === 64);

  // Mismatched fingerprint -> refused as stale_warning_confirmation
  const stale = await exportCleanDocxToPdf(new Uint8Array(docx), {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: 'a'.repeat(64),
  });
  assert.equal(stale.ok, false);
  assert.equal(stale.code, 'stale_warning_confirmation');
  assert.equal(
    stale.reason,
    'Ostrzeżenia eksportu PDF zmieniły się po potwierdzeniu. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  );

  // Exact bound fingerprint -> succeeds with all 7 pages and full Table 2 text preserved
  const accepted = await exportCleanDocxToPdf(new Uint8Array(docx), {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: bothRefused.warningFingerprint,
  });
  assert.equal(accepted.ok, true);
  assert.equal(accepted.pageCount, 7);
  assert.deepEqual(accepted.overlapPages, [1, 3, 4, 5, 6]);
  assert.deepEqual(accepted.warnings, [expectedGlyphSentence, expectedLayoutSentence]);
});

test('R6c-C5 Guard 1 refuses a mutant PDF missing 1 paragraph or multiple paragraphs with exact Polish sentences naming count and shortened quotes', async () => {
  const docx = await readEdytorFixture('umowa-lo.docx');
  const cleanRes = await exportCleanDocxToPdf(new Uint8Array(docx), { timestamp: FIXED_TIMESTAMP });
  assert.equal(cleanRes.ok, true);

  const mutant1 = withoutTextBlock(cleanRes.bytes, 'UMOWA O ŚWIADCZENIE USŁUG');
  const check1 = await verifyPdfExport(new Uint8Array(docx), mutant1, {
    unencodable: [],
    unsupported: [],
  });
  assert.equal(check1.ok, false);
  assert.equal(check1.code, 'incomplete_text');
  assert.equal(check1.missingParagraphCount, 1);
  assert.equal(
    check1.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („UMOWA O ŚWIADCZENIE USŁUG”). Plik PDF nie został zapisany.',
  );

  // Drop first 6 text blocks -> multiple missing paragraphs, quotes first two shortened
  const mutantMany = mutatePdfDropTextBlocks(cleanRes.bytes, (idx) => idx < 6);
  const checkMany = await verifyPdfExport(new Uint8Array(docx), mutantMany, {
    unencodable: [],
    unsupported: [],
  });
  assert.equal(checkMany.ok, false);
  assert.equal(checkMany.code, 'incomplete_text');
  assert.ok((checkMany.missingParagraphCount ?? 0) >= 2);
  assert.equal(checkMany.missingParagraphQuotes?.length, 2);
  assert.equal(
    checkMany.reason,
    `Odmowa zapisu PDF: w wygenerowanym pliku brakuje ${checkMany.missingParagraphCount} akapitów z dokumentu (m.in. „${checkMany.missingParagraphQuotes![0]}”, „${checkMany.missingParagraphQuotes![1]}”). Plik PDF nie został zapisany.`,
  );
});

test('R6c-C6 Guard 1 refuses a mutant PDF missing a footnote, header, or footer paragraph', async () => {
  const docx = await readEdytorFixture('umowa-lo.docx');
  const cleanRes = await exportCleanDocxToPdf(new Uint8Array(docx), { timestamp: FIXED_TIMESTAMP });
  assert.equal(cleanRes.ok, true);

  const mutantNoHf = withoutTextBlock(cleanRes.bytes, 'Umowa syntetyczna');
  const check = await verifyPdfExport(new Uint8Array(docx), mutantNoHf, {
    unencodable: [],
    unsupported: [],
  });
  assert.equal(check.ok, false);
  assert.equal(check.code, 'incomplete_text');
  assert.ok((check.missingParagraphCount ?? 0) >= 1);
  assert.match(check.reason, /^Odmowa zapisu PDF: w wygenerowanym pliku brakuje \d+ akapit/);
});

test('R6c-C7 Guard 3 synthetic positive (tall header overlapping body) and negative (clean header/footer) cases', async () => {
  const baseDocx = await readEdytorFixture('umowa-lo.docx');

  // Negative case: unmodified umowa-lo.docx has both header and footer, zero overlap.
  const cleanRes = await exportCleanDocxToPdf(new Uint8Array(baseDocx), { timestamp: FIXED_TIMESTAMP });
  assert.equal(cleanRes.ok, true);
  assert.deepEqual(cleanRes.overlapPages, []);

  // Positive case: add 6 extra lines to default header (header2.xml) so the header extends past the top margin into body text.
  const tallHeaderDocx = await editZipXml(baseDocx, 'word/header2.xml', (xml) => {
    const extra = Array.from({ length: 6 }, (_, i) =>
      `<w:p><w:r><w:t>Dodatkowa linia nagłówka numer ${i + 1}</w:t></w:r></w:p>`,
    ).join('');
    return xml.replace('</w:hdr>', `${extra}</w:hdr>`);
  });

  const reflowed = await exportCleanDocxToPdf(tallHeaderDocx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(reflowed.ok, true);
  assert.deepEqual(reflowed.overlapPages, []);
  const fixed = await withFixedBodyEdge(tallHeaderDocx, 'top');
  const refused = await exportCleanDocxToPdf(fixed, { timestamp: FIXED_TIMESTAMP });
  assert.equal(refused.ok, false);
  assert.equal(refused.code, 'layout_warnings');
  assert.equal(refused.requiresLayoutConfirmation, true);
  assert.deepEqual(refused.overlapPages, [1]);
  assert.equal(
    refused.reason,
    'Ostrzeżenie: nagłówek nachodzi na treść dokumentu na stronie 1. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );

  const accepted = await exportCleanDocxToPdf(fixed, {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: refused.warningFingerprint,
  });
  assert.equal(accepted.ok, true);
  assert.deepEqual(accepted.overlapPages, [1]);

  // Verify every overlap sentence variant word for word
  assert.equal(
    formatOverlapWarning([1], true, false),
    'Ostrzeżenie: nagłówek nachodzi na treść dokumentu na stronie 1. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
  assert.equal(
    formatOverlapWarning([1, 2], true, false),
    'Ostrzeżenie: nagłówek nachodzi na treść dokumentu na stronach: 1, 2. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
  assert.equal(
    formatOverlapWarning([1], false, true),
    'Ostrzeżenie: stopka nachodzi na treść dokumentu na stronie 1. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
  assert.equal(
    formatOverlapWarning([1, 3, 4, 5, 6], false, true),
    'Ostrzeżenie: stopka nachodzi na treść dokumentu na stronach: 1, 3, 4, 5, 6. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
  assert.equal(
    formatOverlapWarning([1], true, true),
    'Ostrzeżenie: nagłówek lub stopka nachodzą na treść dokumentu na stronie 1. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
  assert.equal(
    formatOverlapWarning([1, 2], true, true),
    'Ostrzeżenie: nagłówek lub stopka nachodzą na treść dokumentu na stronach: 1, 2. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
});

test('R6c-C8 Guard 2 synthetic unencodable single character refuses with exact singular Polish sentence, then succeeds with bound token', async () => {
  const baseDocx = await readEdytorFixture('umowa-lo.docx');
  const withUnsupportedGlyph = await editZipXml(baseDocx, 'word/document.xml', (xml) =>
    xml.replace('UMOWA O ŚWIADCZENIE USŁUG', 'UMOWA ა O ŚWIADCZENIE USŁUG'),
  );
  const refused = await exportCleanDocxToPdf(new Uint8Array(withUnsupportedGlyph), { timestamp: FIXED_TIMESTAMP });
  assert.equal(refused.ok, false);
  assert.equal(refused.code, 'glyph_warnings');
  assert.equal(
    refused.reason,
    'Ostrzeżenie: czcionki PDF nie obsługują znaku „ა” (U+10D0) (w PDF zostanie zastąpiony symbolem zastępczym). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );

  const accepted = await exportCleanDocxToPdf(new Uint8Array(withUnsupportedGlyph), {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: refused.warningFingerprint,
  });
  assert.equal(accepted.ok, true);
});

test('R6c-C9 Guard 1 unreadable PDF + endnote completeness + Guard 2 Polish unsupported construct exact sentences', async () => {
  const baseDocx = await readEdytorFixture('umowa-lo.docx');
  const cleanRes = await exportCleanDocxToPdf(new Uint8Array(baseDocx), { timestamp: FIXED_TIMESTAMP });
  assert.equal(cleanRes.ok, true);

  // 1. Corrupted / non-PDF bytes refused with exact sentence
  const unreadable = await verifyPdfExport(new Uint8Array(baseDocx), Buffer.from('NOT-A-PDF'), {
    unencodable: [],
    unsupported: [],
  });
  assert.equal(unreadable.ok, false);
  assert.equal(unreadable.code, 'incomplete_text');
  assert.equal(
    unreadable.reason,
    'Odmowa zapisu PDF: nie udało się odczytać tekstu wygenerowanego pliku PDF. Plik PDF nie został zapisany.',
  );

  // 2. Unsupported construct warning (Polish translation, plus unknown construct generic Polish fallback)
  const unsupportedOnly = await verifyPdfExport(new Uint8Array(baseDocx), cleanRes.bytes, {
    unencodable: [],
    unsupported: [{ construct: 'imageSource', pageIndex: 0, detail: 'remote image' }],
  });
  assert.equal(unsupportedOnly.ok, false);
  assert.equal(unsupportedOnly.code, 'glyph_warnings');
  assert.equal(
    unsupportedOnly.reason,
    'Ostrzeżenie: eksport PDF nie obsługuje części elementów dokumentu (obrazy zewnętrzne lub niedostępne). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );

  const unknownConstruct = await verifyPdfExport(new Uint8Array(baseDocx), cleanRes.bytes, {
    unencodable: [],
    unsupported: [{ construct: 'someFutureConstruct', pageIndex: 0, detail: 'future' }],
  });
  assert.equal(unknownConstruct.ok, false);
  assert.equal(
    unknownConstruct.reason,
    'Ostrzeżenie: eksport PDF nie obsługuje części elementów dokumentu (inne nieobsługiwane elementy dokumentu). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );

  const bothGlyphAndUnsupported = await verifyPdfExport(new Uint8Array(baseDocx), cleanRes.bytes, {
    unencodable: [{ codePoint: 0x2211, family: 'Calibri', weight: 400, italic: false }],
    unsupported: [{ construct: 'imageSource', pageIndex: 0, detail: 'remote image' }],
  });
  assert.equal(bothGlyphAndUnsupported.ok, false);
  assert.equal(bothGlyphAndUnsupported.code, 'glyph_warnings');
  assert.equal(
    bothGlyphAndUnsupported.reason,
    'Ostrzeżenie: czcionki PDF nie obsługują znaku „∑” (U+2211) oraz pominięto nieobsługiwane elementy (obrazy zewnętrzne lub niedostępne). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );

  // 3. Synthetic endnote paragraph in docx: clean PDF exported from it must include the endnote,
  // and verifying the same docx against a PDF without the endnote must refuse!
  const zip = await JSZip.loadAsync(baseDocx);
  const docXml = await zip.file('word/document.xml')!.async('string');
  zip.file(
    'word/document.xml',
    docXml.replace(
      'wynagrodzenia.</w:t></w:r>',
      'wynagrodzenia.</w:t></w:r><w:r><w:endnoteReference w:id="2"/></w:r>',
    ),
  );
  zip.file(
    'word/endnotes.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
      '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>' +
      '<w:endnote w:id="2"><w:p><w:r><w:t>Przypis końcowy syntetyczny: termin liczy się w dniach roboczych.</w:t></w:r></w:p></w:endnote>' +
      '</w:endnotes>',
  );
  const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file(
    'word/_rels/document.xml.rels',
    relsXml.replace(
      '</Relationships>',
      '<Relationship Id="rIdEndnotes99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>',
    ),
  );
  const ctXml = await zip.file('[Content_Types].xml')!.async('string');
  if (!ctXml.includes('endnotes.xml')) {
    zip.file(
      '[Content_Types].xml',
      ctXml.replace(
        '</Types>',
        '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/></Types>',
      ),
    );
  }
  const docxWithEndnote = new Uint8Array(await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));

  const endnoteExport = await exportCleanDocxToPdf(docxWithEndnote, { timestamp: FIXED_TIMESTAMP });
  assert.equal(endnoteExport.ok, true);

  // Mutant PDF #1 (cleanRes.bytes, which lacks both the endnote callout mark on the body paragraph
  // and the endnote itself) must be refused by Guard 1!
  const missingEndnoteAndCallout = await verifyPdfExport(docxWithEndnote, cleanRes.bytes, {
    unencodable: [],
    unsupported: [],
  });
  assert.equal(missingEndnoteAndCallout.ok, false);
  assert.equal(missingEndnoteAndCallout.code, 'incomplete_text');
  assert.equal(
    missingEndnoteAndCallout.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 2 akapitów z dokumentu (m.in. „Strony ustalają, że Wykonawca zapłaci karę w wysokości 10%…”, „Przypis końcowy syntetyczny: termin liczy się w dniach robo…”). Plik PDF nie został zapisany.',
  );

  // Mutant PDF #2 (endnoteExport.bytes with ONLY the endnote text block dropped; body callout intact)
  // must refuse with exact 1-paragraph sentence naming the endnote!
  const endnoteOnlyMutant = withoutTextBlock(endnoteExport.bytes, 'Przypis końcowy');
  assert.ok(extractPdfPages(endnoteOnlyMutant).pages[0].text.includes('Strony ustalają'));
  const missingEndnoteOnly = await verifyPdfExport(docxWithEndnote, endnoteOnlyMutant, {
    unencodable: [],
    unsupported: [],
  });
  assert.equal(missingEndnoteOnly.ok, false);
  assert.equal(missingEndnoteOnly.code, 'incomplete_text');
  assert.equal(
    missingEndnoteOnly.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („Przypis końcowy syntetyczny: termin liczy się w dniach robo…”). Plik PDF nie został zapisany.',
  );
});
