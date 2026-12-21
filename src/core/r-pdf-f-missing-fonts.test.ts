import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { FOLIO_FONT_FAMILIES } from '@stll/folio-fonts';
import { resolveBundledReplacement } from './pdf-fonts';
import JSZip from 'jszip';
import {
  buildFontWarning,
  detectMissingPdfFonts,
  exportCleanDocxToPdf,
} from './export-pdf';
import { extractPdfPages } from './pdf-text-extract';
import { buildTc11SyntheticDocx } from '../../tests/helpers/tc11-fixture';

test('PDF text families follow the installed catalogue without promoting glyph fallbacks', () => {
  const fonts = new Map();
  for (const { family, role } of FOLIO_FONT_FAMILIES) {
    const result = resolveBundledReplacement(family, fonts);
    assert.equal(result.covered, role === 'text', family);
    if (result.covered) assert.equal(result.substitutedWith, family);
  }
  const verdana = resolveBundledReplacement('Verdana', fonts);
  assert.equal(verdana.covered, false);
  assert.equal(verdana.substitutedWith, 'Montserrat');
});

const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';
const WORD_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/word');
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const A_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

test('R-PDF-F-1 custom font KancelariaCustomSans with altName Calibri warns, resolves altName to Carlito, and embeds Carlito in PDF', async () => {
  const docx = await buildTc11SyntheticDocx({ includeNestedIfPage: false });
  const res = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });

  assert.equal(res.ok, false);
  assert.equal(res.code, 'font_warnings');
  assert.equal(res.requiresFontConfirmation, true);
  assert.equal(res.requiresGlyphConfirmation, false);
  assert.equal(res.requiresLayoutConfirmation, false);
  assert.deepEqual(res.missingFonts, [
    {
      requested: 'KancelariaCustomSans',
      altName: 'Calibri',
      substitutedWith: 'Carlito',
      sources: ['document', 'footer'],
    },
  ]);

  const expectedWarning =
    'Ostrzeżenie: dokument używa czcionki spoza zestawu PDF: „KancelariaCustomSans” → Carlito (wg altName: Calibri) — inne szerokości znaków mogą zmienić podział stron i układ podpisów. Potwierdź zapis mimo to, aby utworzyć plik PDF.';
  assert.equal(res.fontWarning, expectedWarning);
  assert.equal(res.reason, expectedWarning);
  assert.deepEqual(res.warnings, [expectedWarning]);
  assert.ok(typeof res.warningFingerprint === 'string' && res.warningFingerprint.length === 64);

  // Stale confirmation fingerprint must be refused
  const stale = await exportCleanDocxToPdf(docx, {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: '0'.repeat(64),
  });
  assert.equal(stale.ok, false);
  assert.equal(stale.code, 'stale_warning_confirmation');

  // Confirming succeeds and actually embeds Carlito (honoring w:altName="Calibri") rather than Arimo
  const confirmed = await exportCleanDocxToPdf(docx, {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: res.warningFingerprint,
  });
  assert.equal(confirmed.ok, true);
  assert.equal(confirmed.pageCount, 1);
  assert.deepEqual(confirmed.missingFonts, res.missingFonts);
  assert.deepEqual(confirmed.warnings, [expectedWarning]);

  const baseFonts = Buffer.from(confirmed.bytes).toString('latin1').match(/\/BaseFont\s+\/[^\s/<>]+/g) ?? [];
  assert.ok(
    baseFonts.some((f) => /Carlito/i.test(f)),
    `Expected PDF to embed Carlito via w:altName="Calibri", got BaseFonts: ${JSON.stringify(baseFonts)}`,
  );
  assert.equal(
    baseFonts.some((f) => /Arimo/i.test(f)),
    false,
    `PDF must not fall back to Arimo when w:altName="Calibri" resolves to Carlito, got: ${JSON.stringify(baseFonts)}`,
  );
});

test('R-PDF-F-2 (TC-11 full) KancelariaCustomSans (altName Calibri) + Polish diacritics + § + nested IF/PAGE passes Guard 1/2 with font warning and 100% extractable text', async () => {
  const docx = await buildTc11SyntheticDocx({ includeNestedIfPage: true });
  const res = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });

  assert.equal(res.ok, false);
  assert.equal(res.code, 'font_warnings');
  assert.ok(res.fontWarning?.includes('KancelariaCustomSans'));
  assert.ok(res.fontWarning?.includes('Carlito'));
  assert.ok(res.fontWarning?.includes('Calibri'));
  assert.ok(typeof res.warningFingerprint === 'string' && res.warningFingerprint.length === 64);

  const confirmed = await exportCleanDocxToPdf(docx, {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: res.warningFingerprint,
  });
  assert.equal(confirmed.ok, true);
  assert.equal(confirmed.pageCount, 1);
  assert.deepEqual(confirmed.unencodable, []);
  assert.deepEqual(confirmed.unsupported, []);
  assert.deepEqual(confirmed.overlapPages, []);

  const extracted = extractPdfPages(confirmed.bytes);
  assert.equal(extracted.pageCount, 1);
  const fullText = extracted.pages.map((p) => p.text).join('\n');
  for (const ch of ['ą', 'ć', 'ę', 'ł', 'ń', 'ó', 'ś', 'ź', 'ż', 'Ą', 'Ć', 'Ę', 'Ł', 'Ń', 'Ó', 'Ś', 'Ź', 'Ż', '§']) {
    assert.ok(fullText.includes(ch), `Missing character "${ch}" in extracted PDF text`);
  }
  assert.ok(fullText.includes('Strona pierwsza'), 'Nested IF/PAGE cached result must be extracted');
});

test('R-PDF-F-3 detects missing fonts from runs, style basedOn chains, theme1.xml, and headers; ignores unused styles, deleted runs, and embedded fonts', async () => {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>' +
      '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
      '</Types>',
  );

  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  );

  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rIdFonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>' +
      '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '<Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
      '</Relationships>',
  );

  zip.file(
    'word/_rels/fontTable.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdEmbed1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/>' +
      '</Relationships>',
  );
  zip.file('word/fonts/font1.odttf', Buffer.from('synthetic-embedded-font-placeholder'));

  zip.file(
    'word/fontTable.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:fonts ${W_NS}>` +
      `<w:font w:name="KancelariaSerif"><w:family w:val="roman"/></w:font>` +
      `<w:font w:name="KancelariaMono"><w:pitch w:val="fixed"/></w:font>` +
      `<w:font w:name="KancelariaEmbedded"><w:embedRegular r:id="rIdEmbed1"/></w:font>` +
      `<w:font w:name="UnusedStyleFont"><w:family w:val="swiss"/></w:font>` +
      `</w:fonts>`,
  );

  zip.file(
    'word/theme/theme1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<a:theme ${A_NS} name="KancelariaTheme">` +
      `<a:themeElements><a:fontScheme name="Kancelaria">` +
      `<a:majorFont><a:latin typeface="KancelariaThemeDisplay"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
      `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>` +
      `</a:fontScheme></a:themeElements></a:theme>`,
  );

  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:styles ${W_NS}>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
      `<w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/></w:rPr>` +
      `</w:style>` +
      `<w:style w:type="paragraph" w:styleId="BaseClause">` +
      `<w:rPr><w:rFonts w:ascii="KancelariaSerif" w:hAnsi="KancelariaSerif"/></w:rPr>` +
      `</w:style>` +
      `<w:style w:type="paragraph" w:styleId="ChildClause">` +
      `<w:basedOn w:val="BaseClause"/>` +
      `</w:style>` +
      `<w:style w:type="paragraph" w:styleId="ThemeHeading">` +
      `<w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/></w:rPr>` +
      `</w:style>` +
      `<w:style w:type="paragraph" w:styleId="UnusedStyle">` +
      `<w:rPr><w:rFonts w:ascii="UnusedStyleFont" w:hAnsi="UnusedStyleFont"/></w:rPr>` +
      `</w:style>` +
      `</w:styles>`,
  );

  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:hdr ${W_NS}><w:p><w:r><w:rPr><w:rFonts w:ascii="KancelariaMono" w:hAnsi="KancelariaMono"/></w:rPr><w:t>Nagłówek sygnatury</w:t></w:r></w:p></w:hdr>`,
  );

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document ${W_NS}><w:body>` +
      // Theme font (majorHAnsi -> KancelariaThemeDisplay)
      `<w:p><w:pPr><w:pStyle w:val="ThemeHeading"/></w:pPr><w:r><w:t>Tytuł z motywu</w:t></w:r></w:p>` +
      // Inherited via basedOn chain (ChildClause -> BaseClause -> KancelariaSerif -> Tinos via w:family="roman")
      `<w:p><w:pPr><w:pStyle w:val="ChildClause"/></w:pPr><w:r><w:t>Paragraf dziedziczony ze stylu</w:t></w:r></w:p>` +
      // Direct run font (Georgia -> Tinos)
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr><w:t>Tekst w Georgia</w:t></w:r></w:p>` +
      // Embedded font in fontTable.xml -> NOT missing
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="KancelariaEmbedded" w:hAnsi="KancelariaEmbedded"/></w:rPr><w:t>Tekst w czcionce osadzonej</w:t></w:r></w:p>` +
      // Deleted run with DeletedOnlyFont -> NOT missing
      `<w:p><w:del w:id="1" w:author="Jan"><w:r><w:rPr><w:rFonts w:ascii="DeletedOnlyFont" w:hAnsi="DeletedOnlyFont"/></w:rPr><w:delText>Usunięty tekst</w:delText></w:r></w:del></w:p>` +
      // Empty paragraph with EmptyParaFont -> NOT missing
      `<w:p><w:pPr><w:rPr><w:rFonts w:ascii="EmptyParaFont" w:hAnsi="EmptyParaFont"/></w:rPr></w:pPr></w:p>` +
      // Standard Calibri from Normal (minorHAnsi) -> NOT missing
      `<w:p><w:r><w:t>Zwykły akapit w Calibri</w:t></w:r></w:p>` +
      `<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"/></w:sectPr>` +
      `</w:body></w:document>`,
  );

  const bytes = new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
  const missing = await detectMissingPdfFonts(bytes);

  assert.deepEqual(missing, [
    { requested: 'Georgia', substitutedWith: 'Tinos', sources: ['document'] },
    { requested: 'KancelariaMono', substitutedWith: 'Cousine', sources: ['header'] },
    { requested: 'KancelariaSerif', substitutedWith: 'Tinos', sources: ['document'] },
    { requested: 'KancelariaThemeDisplay', substitutedWith: 'Arimo', sources: ['document'] },
  ]);

  const warning = buildFontWarning(missing);
  assert.ok(warning);
  assert.match(warning, /dokument używa czcionek spoza zestawu PDF:/);
  assert.match(warning, /„Georgia” → Tinos/);
  assert.match(warning, /„KancelariaMono” → Cousine/);
  assert.match(warning, /„KancelariaSerif” → Tinos/);
  assert.match(warning, /„KancelariaThemeDisplay” → Arimo/);
  assert.match(warning, /podział stron i układ podpisów/);
});

test('R-PDF-F-4 standard PDF fixtures have zero false-positive missingFonts', async () => {
  for (const [dir, file] of [
    [EDYTOR_FIXTURES, 'umowa-lo.docx'],
    [WORD_FIXTURES, 'wzor-umowy-liceum.docx'],
    [WORD_FIXTURES, 'regulamin-pracy-kprm.docx'],
    [WORD_FIXTURES, 'formularz-ofertowy-arimr.docx'],
  ] as const) {
    const bytes = new Uint8Array(await fs.readFile(path.join(dir, file)));
    const missing = await detectMissingPdfFonts(bytes);
    assert.deepEqual(missing, [], `${file} must have zero false-positive missingFonts`);
  }
});

test('R-PDF-F-4 combined glyph + font warnings produce export_warnings', async () => {
  const tc11 = await buildTc11SyntheticDocx({ includeNestedIfPage: false });
  const zip = await JSZip.loadAsync(tc11);
  const docXml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', docXml.replace('UMOWA SYNTETYCZNA TC-11', 'UMOWA ა SYNTETYCZNA TC-11'));
  const combinedDocx = new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));

  const combined = await exportCleanDocxToPdf(combinedDocx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(combined.ok, false);
  assert.equal(combined.code, 'export_warnings');
  assert.equal(combined.requiresGlyphConfirmation, true);
  assert.equal(combined.requiresFontConfirmation, true);
  assert.ok(combined.glyphWarning?.includes('U+10D0'));
  assert.ok(combined.fontWarning?.includes('KancelariaCustomSans'));
  assert.equal(combined.warnings?.length, 2);

  const confirmed = await exportCleanDocxToPdf(combinedDocx, {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: combined.warningFingerprint,
  });
  assert.equal(confirmed.ok, true);
  assert.equal(confirmed.warnings.length, 2);
  assert.equal(confirmed.missingFonts.length, 1);
});
