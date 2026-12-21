/**
 * R6c-B tests reproducing the independent review (Opus) blockers B1, B2, should-fix items, and nits.
 * Every reproduce test is written against the existing `daa5108` exports so it fails on assertions
 * (never on an import error) before the R6c-B fixes are applied.
 */
import { withFixedBodyEdge } from '../../tests/helpers/pdf-warning-fixture';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import { exportCleanDocxToPdf, verifyPdfExport } from './export-pdf';

const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';

const escXml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const paraXml = (t: string) => `<w:p><w:r><w:t xml:space="preserve">${escXml(t)}</w:t></w:r></w:p>`;

async function makeSyntheticDocx(body: string[], header?: string[]): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `${header ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ''}` +
      `</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`,
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `${header ? '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' : ''}` +
      `</Relationships>`,
  );
  const ns =
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  if (header) {
    zip.file('word/header1.xml', `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${ns}>${header.map(paraXml).join('')}</w:hdr>`);
  }
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${ns}><w:body>${body.map(paraXml).join('')}` +
      `<w:sectPr>${header ? '<w:headerReference w:type="default" r:id="rIdH"/>' : ''}` +
      `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>` +
      `</w:sectPr></w:body></w:document>`,
  );
  return new Uint8Array(await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

async function editPart(bytes: Uint8Array, part: string, transform: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const entry = zip.file(part);
  assert.ok(entry, `${part} missing`);
  const before = await entry.async('string');
  const after = transform(before);
  assert.notEqual(after, before, `transform must modify ${part}`);
  zip.file(part, after);
  return new Uint8Array(await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

function transformPage1ContentStream(pdfBytes: Uint8Array, transform: (content: string) => string): Uint8Array {
  const buf = Buffer.from(pdfBytes);
  const latin1 = buf.toString('latin1');
  const pageMatch = latin1.match(/\/Type\s*\/Page\b(?!s)[\s\S]*?\/Contents\s+(\d+)\s+0\s+R/);
  assert.ok(pageMatch, 'Expected page /Contents ref');
  const objNum = Number(pageMatch[1]);
  const re = new RegExp(`(?:^|\\r?\\n)${objNum}\\s+0\\s+obj\\b`);
  const m = re.exec(latin1);
  assert.ok(m, `Object ${objNum} not found`);
  const objStart = m.index + (m[0].startsWith('\r\n') ? 2 : m[0].startsWith('\n') ? 1 : 0);
  const objEnd = latin1.indexOf('endobj', objStart) + 'endobj'.length;
  const chunk = buf.subarray(objStart, objEnd);
  const chunkLatin1 = chunk.toString('latin1');
  const streamIdx = chunkLatin1.indexOf('stream');
  let rawStart = streamIdx + 'stream'.length;
  if (chunk[rawStart] === 0x0d && chunk[rawStart + 1] === 0x0a) rawStart += 2;
  else if (chunk[rawStart] === 0x0a || chunk[rawStart] === 0x0d) rawStart += 1;
  const endstreamIdx = chunk.indexOf(Buffer.from('endstream'), rawStart);
  let compressed = chunk.subarray(rawStart, endstreamIdx);
  while (compressed.length > 0 && (compressed[compressed.length - 1] === 0x0a || compressed[compressed.length - 1] === 0x0d)) {
    compressed = compressed.subarray(0, compressed.length - 1);
  }
  const inflated = zlib.inflateSync(compressed).toString('latin1');
  const next = transform(inflated);
  assert.notEqual(next, inflated, 'PDF content transform must change the stream');
  const recompressed = zlib.deflateSync(Buffer.from(next, 'latin1'));
  const rebuilt = Buffer.concat([
    Buffer.from(`${objNum} 0 obj\n<</Filter /FlateDecode /Length ${recompressed.length}>>\nstream\n`, 'latin1'),
    recompressed,
    Buffer.from('\nendstream\nendobj', 'latin1'),
  ]);
  return new Uint8Array(Buffer.concat([buf.subarray(0, objStart), rebuilt, buf.subarray(objEnd)]));
}

test('R6c-B1 (mut1) Guard 1 must refuse dropped paragraphs even when their text occurs inside other paragraphs, across boundaries, or in body instead of header', async () => {
  const diag = { unencodable: [], unsupported: [] };

  async function assertDroppedRefused(label: string, full: Uint8Array, lossy: Uint8Array) {
    const fullSelf = await exportCleanDocxToPdf(full, { timestamp: FIXED_TIMESTAMP });
    assert.equal(fullSelf.ok, true, `${label}: full document own PDF must pass`);

    const lossyPdf = await exportCleanDocxToPdf(lossy, { timestamp: FIXED_TIMESTAMP });
    assert.equal(lossyPdf.ok, true, `${label}: lossy fixture PDF must export`);

    const verified = await verifyPdfExport(full, lossyPdf.bytes, diag);
    assert.equal(verified.ok, false, `${label}: missing paragraph must be REFUSED by Guard 1`);
    assert.equal(verified.code, 'incomplete_text', `${label}: expected incomplete_text`);
  }

  // S1: "§ 1" missing while "§ 11" remains
  const b1 = ['§ 1', 'Przedmiot umowy jest określony w załączniku.', '§ 11', 'Postanowienia końcowe.'];
  await assertDroppedRefused('S1', await makeSyntheticDocx(b1), await makeSyntheticDocx(b1.filter((p) => p !== '§ 1')));

  // S2: paragraph that is a prefix of the next paragraph dropped
  const b2 = [
    'Wykonawca nie odpowiada za szkody pośrednie',
    'Wykonawca nie odpowiada za szkody pośrednie, chyba że wyrządził je umyślnie.',
  ];
  await assertDroppedRefused('S2', await makeSyntheticDocx(b2), await makeSyntheticDocx([b2[1]]));

  // S3: paragraph spelled by end of P1 + start of P2 dropped
  const b3 = ['Strona pierwsza: Kara umowna', 'wynosi 10%.', 'Kara umowna wynosi 10%.'];
  await assertDroppedRefused('S3', await makeSyntheticDocx(b3), await makeSyntheticDocx(b3.slice(0, 2)));

  // S4: one-word paragraph "Tak" dropped while "Tak" appears in another paragraph
  const b4 = ['Tak', 'Czy Wykonawca wyraża zgodę? Tak, w zakresie określonym w § 2.'];
  await assertDroppedRefused('S4', await makeSyntheticDocx(b4), await makeSyntheticDocx([b4[1]]));

  // S5: header "Umowa nr 7/2026" missing while body quotes it
  const body5 = ['Umowa nr 7/2026 zawarta w Warszawie.', 'Treść.'];
  await assertDroppedRefused('S5', await makeSyntheticDocx(body5, ['Umowa nr 7/2026']), await makeSyntheticDocx(body5));

  // S7: signature lines "Zamawiający" and "Wykonawca" dropped while body contains both words
  const b7 = ['Zamawiający zapłaci Wykonawcy wynagrodzenie.', 'Zamawiający', 'Wykonawca'];
  await assertDroppedRefused('S7', await makeSyntheticDocx(b7), await makeSyntheticDocx([b7[0]]));
});

test('R6c-B2 (g3) Guard 3 must detect overlap when a single header paragraph wraps across lines or uses <w:br/>', async () => {
  const base = new Uint8Array(await fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx')));

  // Case B: single long wrapped header paragraph extending down into body text
  const longText =
    'Dodatkowy długi akapit nagłówka, który zawija się na wiele linii i zajmuje tyle samo miejsca co sześć osobnych linii nagłówka. '.repeat(
      3,
    );
  const wrappedHeader = await editPart(base, 'word/header2.xml', (x) =>
    x.replace('</w:hdr>', `<w:p><w:r><w:t>${longText}</w:t></w:r></w:p></w:hdr>`),
  );
  const resWrapped = await exportCleanDocxToPdf(await withFixedBodyEdge(wrappedHeader, 'top'), { timestamp: FIXED_TIMESTAMP });
  assert.equal(resWrapped.ok, false, 'Wrapped tall header overlapping body must warn');
  assert.equal(resWrapped.code, 'layout_warnings');
  assert.deepEqual(resWrapped.overlapPages, [1]);
  assert.equal(
    resWrapped.reason,
    'Ostrzeżenie: nagłówek nachodzi na treść dokumentu na stronie 1. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );

  // Case C: single header paragraph with 6 <w:br/> line breaks extending down into body text
  const brs = Array.from({ length: 6 }, (_, i) => `<w:t>Linia ${i + 1} nagłówka z łamaniem</w:t><w:br/>`).join('');
  const brHeader = await editPart(base, 'word/header2.xml', (x) =>
    x.replace('</w:hdr>', `<w:p><w:r>${brs}</w:r></w:p></w:hdr>`),
  );
  const resBr = await exportCleanDocxToPdf(await withFixedBodyEdge(brHeader, 'top'), { timestamp: FIXED_TIMESTAMP });
  assert.equal(resBr.ok, false, 'Header with <w:br/> overlapping body must warn');
  assert.equal(resBr.code, 'layout_warnings');
  assert.deepEqual(resBr.overlapPages, [1]);
  assert.equal(
    resBr.reason,
    'Ostrzeżenie: nagłówek nachodzi na treść dokumentu na stronie 1. Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
});

test('R6c-B3 (g3b) Guard 3 must NOT raise a false overlap warning when a body paragraph quotes the exact header text', async () => {
  const base = new Uint8Array(await fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx')));
  const quotingBody = await editPart(base, 'word/document.xml', (x) =>
    x.replace(
      /(<w:sectPr)/,
      '<w:p><w:r><w:t>Umowa syntetyczna nr 7/2026 — egzemplarz próbny</w:t></w:r></w:p>$1',
    ),
  );
  const res = await exportCleanDocxToPdf(quotingBody, { timestamp: FIXED_TIMESTAMP });
  assert.equal(res.ok, true, `Body quoting header text must not raise false overlap: ${res.ok ? '' : res.reason}`);
  assert.deepEqual(res.overlapPages, []);
});

test('R6c-B4 (mut2) Guard 1 must ignore invisible PDF text (3 Tr, off-page CTM, empty re W n clip)', async () => {
  const docx = new Uint8Array(await fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx')));
  const baseline = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(baseline.ok, true);
  const diag = { unencodable: [], unsupported: [] };

  // 1. Render mode 3 (invisible text) -> must be refused
  const invisiblePdf = transformPage1ContentStream(baseline.bytes, (c) => c.replace(/BT\n/g, 'BT\n3 Tr\n'));
  const resInv = await verifyPdfExport(docx, invisiblePdf, diag);
  assert.equal(resInv.ok, false, '3 Tr invisible text must be refused by Guard 1');
  assert.equal(resInv.code, 'incomplete_text');

  // 2. All text translated off the page box -> must be refused
  const offPagePdf = transformPage1ContentStream(baseline.bytes, (c) =>
    c.replace('0.75 0 0 -0.75 0 841.9 cm', '0.75 0 0 -0.75 0 -5000 cm'),
  );
  const resOff = await verifyPdfExport(docx, offPagePdf, diag);
  assert.equal(resOff.ok, false, 'Off-page text must be refused by Guard 1');
  assert.equal(resOff.code, 'incomplete_text');

  // 3. All text clipped to an empty rectangle (0 0 0 0 re W n) -> must be refused
  const clippedPdf = transformPage1ContentStream(baseline.bytes, (c) =>
    c.replace('0.75 0 0 -0.75 0 841.9 cm', '0.75 0 0 -0.75 0 841.9 cm\n0 0 0 0 re W n'),
  );
  const resClip = await verifyPdfExport(docx, clippedPdf, diag);
  assert.equal(resClip.ok, false, 'Text outside active clip rect must be refused by Guard 1');
  assert.equal(resClip.code, 'incomplete_text');
});

test('R6c-B5 unsupported-element warning must use Polish descriptions instead of raw English construct names', async () => {
  const docx = new Uint8Array(await fs.readFile(path.join(EDYTOR_FIXTURES, 'umowa-lo.docx')));
  const cleanRes = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(cleanRes.ok, true);

  const unsupported = await verifyPdfExport(docx, cleanRes.bytes, {
    unencodable: [],
    unsupported: [{ construct: 'imageSource', pageIndex: 0, detail: 'remote image' }],
  });
  assert.equal(unsupported.ok, false);
  assert.equal(unsupported.code, 'glyph_warnings');
  assert.equal(unsupported.reason.includes('imageSource'), false, 'must not leak raw English construct identifier');
  assert.equal(
    unsupported.reason,
    'Ostrzeżenie: eksport PDF nie obsługuje części elementów dokumentu (obrazy zewnętrzne lub niedostępne). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
});

test('R6c-B6 paragraph consisting only of unencodable characters is named in the glyph warning', async () => {
  const docx = await makeSyntheticDocx(['Pierwszy akapit zwykły.', 'ა', 'Trzeci akapit zwykły.']);
  const res = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(res.ok, false);
  assert.equal(res.code, 'glyph_warnings');
  assert.equal(
    res.reason,
    'Ostrzeżenie: czcionki PDF nie obsługują znaku „ა” (U+10D0) (w PDF zostanie zastąpiony symbolem zastępczym; dotyczy całego akapitu „ა”). Potwierdź zapis mimo to, aby utworzyć plik PDF.',
  );
});
