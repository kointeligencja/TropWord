import assert from 'node:assert/strict';
import test from 'node:test';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import { exportCleanDocxToPdf, verifyPdfExport } from './export-pdf';

const FIXED_TIMESTAMP = '2026-12-08T12:00:00Z';

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const P = (t: string, ppr = '') =>
  `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`;
const EMPTY_P = '<w:p/>';
const BR = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const FILL = (n: number, tag = 'F') =>
  Array.from({ length: n }, (_, i) => P(`${tag}${i} Akapit wypełniający numer ${i} z unikalną treścią do testów strażnika.`)).join('');
const FLD = (instr: string, cached: string, pre = '') =>
  `<w:p>${pre ? `<w:r><w:t xml:space="preserve">${esc(pre)}</w:t></w:r>` : ''}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${esc(instr)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${cached ? `<w:r><w:t xml:space="preserve">${esc(cached)}</w:t></w:r>` : ''}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;

interface SectionSpec {
  body: string;
  refs?: Array<['header' | 'footer', 'default' | 'first' | 'even', string]>;
  titlePg?: boolean;
  top?: number;
  bottom?: number;
  headerDist?: number;
  footerDist?: number;
}

async function buildSectionsDocx(
  sections: SectionSpec[],
  parts: Record<string, string>,
  extraFiles?: (zip: JSZip) => void,
): Promise<Uint8Array> {
  const zip = new JSZip();
  const ov: string[] = [];
  const rels: string[] = [];

  for (const [name, inner] of Object.entries(parts)) {
    const isFooter = name.startsWith('footer');
    ov.push(
      `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${isFooter ? 'footer' : 'header'}+xml"/>`,
    );
    rels.push(
      `<Relationship Id="r_${name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${isFooter ? 'footer' : 'header'}" Target="${name}.xml"/>`,
    );
    zip.file(`word/${name}.xml`, `<?xml version="1.0" encoding="UTF-8"?><w:${isFooter ? 'ftr' : 'hdr'} ${NS}>${inner}</w:${isFooter ? 'ftr' : 'hdr'}>`);
  }

  const sectPrXml = (s: SectionSpec) =>
    `<w:sectPr>${(s.refs ?? []).map(([k, t, p]) => `<w:${k}Reference w:type="${t}" r:id="r_${p}"/>`).join('')}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="${s.top ?? 1417}" w:right="1417" w:bottom="${s.bottom ?? 1417}" w:left="1417" w:header="${s.headerDist ?? 708}" w:footer="${s.footerDist ?? 708}" w:gutter="0"/>${s.titlePg ? '<w:titlePg/>' : ''}</w:sectPr>`;

  let bodyXml = '';
  sections.forEach((s, i) => {
    if (i < sections.length - 1) bodyXml += s.body + `<w:p><w:pPr>${sectPrXml(s)}</w:pPr></w:p>`;
    else bodyXml += s.body + sectPrXml(s);
  });

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${ov.join('')}</Types>`,
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
  );
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${bodyXml}</w:body></w:document>`);
  if (extraFiles) extraFiles(zip);
  return new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }));
}

function makeTinyPng(w: number, h: number): Buffer {
  const crcT = new Int32Array(256).map((_, n) => {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c;
  });
  const crc = (b: Buffer) => {
    let c = -1;
    for (const x of b) c = crcT[(c ^ x) & 255] ^ (c >>> 8);
    return (c ^ -1) >>> 0;
  };
  const chunk = (t: string, d: Buffer) => {
    const l = Buffer.alloc(4);
    l.writeUInt32BE(d.length);
    const td = Buffer.concat([Buffer.from(t), d]);
    const c = Buffer.alloc(4);
    c.writeUInt32BE(crc(td));
    return Buffer.concat([l, td, c]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  const raw = Buffer.alloc((w * 3 + 1) * h, 0x80);
  for (let y = 0; y < h; y += 1) raw[y * (w * 3 + 1)] = 0;
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', ihdr),
    chunk('IDAT', zlib.deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

async function renderPdfBytes(docxBytes: Uint8Array): Promise<Uint8Array> {
  const first = await exportCleanDocxToPdf(docxBytes, { timestamp: FIXED_TIMESTAMP });
  if (first.ok) return first.bytes;
  if ('warningFingerprint' in first && first.warningFingerprint) {
    const second = await exportCleanDocxToPdf(docxBytes, {
      timestamp: FIXED_TIMESTAMP,
      confirmWarningsFingerprint: first.warningFingerprint,
    });
    if (second.ok) return second.bytes;
  }
  throw new Error(`Expected PDF export to succeed, got: ${JSON.stringify(first)}`);
}

test('R6c-E1 (Blocker 1a / d4) header/footer at the margin reflow unless fixed margins force a confirmable overlap', async () => {
  const cases: Array<[number, number, number, number]> = [
    [709, 709, 709, 709],
    [851, 1134, 851, 1134],
    [567, 708, 567, 708],
    [0, 708, 0, 708],
  ];

  for (const [top, headerDist, bottom, footerDist] of cases) {
    const make = (fixed: boolean) => buildSectionsDocx(
      [
        {
          body: FILL(3) + BR + FILL(3, 'G'),
          refs: [
            ['header', 'default', 'header1'],
            ['footer', 'default', 'footer1'],
          ],
          top: fixed ? -Math.max(1, top) : top,
          bottom: fixed ? -Math.max(1, bottom) : bottom,
          headerDist,
          footerDist,
        },
      ],
      {
        header1: P('Kancelaria Adwokacka — pismo procesowe'),
        footer1: FLD('PAGE', '1', 'Strona '),
      },
    );

    const reflowed = await exportCleanDocxToPdf(await make(false), { timestamp: FIXED_TIMESTAMP });
    assert.equal(reflowed.ok, true, `top=${top} header=${headerDist}: Word grows positive margins to clear the header`);
    const docx = await make(true);
    const first = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(first.ok, false, `top=${top} header=${headerDist}: expected layout_warnings`);
    assert.equal(
      first.code,
      'layout_warnings',
      `top=${top} header=${headerDist}: expected layout_warnings, got ${first.code}: ${first.reason}`,
    );
    assert.ok(first.warningFingerprint);
    const confirmed = await exportCleanDocxToPdf(docx, {
      timestamp: FIXED_TIMESTAMP,
      confirmWarningsFingerprint: first.warningFingerprint,
    });
    assert.equal(confirmed.ok, true, `top=${top} header=${headerDist}: confirmed retry must succeed`);
  }
});

test('R6c-E2 (Blocker 1b / d5) letterhead with 2 cm logo above firm name in header returns confirmable layout_warnings, not incomplete_text', async () => {
  const emuH = 720000; // 2 cm ≈ 56.7 pt
  const imgPara =
    `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
    `<wp:extent cx="1800000" cy="${emuH}"/><wp:docPr id="1" name="Logo"/>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="${emuH}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

  const make = (top: number) => buildSectionsDocx(
    [{ body: FILL(3) + BR + FILL(3, 'G'), refs: [['header', 'default', 'header1']], top }],
    { header1: imgPara + P('Kancelaria Adwokacka Jan Przykładowy') },
    (zip) => {
      zip.file('word/media/logo.png', makeTinyPng(20, 8));
      zip.file(
        'word/_rels/header1.xml.rels',
        '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/></Relationships>',
      );
    },
  );

  const reflowed = await exportCleanDocxToPdf(await make(1417), { timestamp: FIXED_TIMESTAMP });
  assert.equal(reflowed.ok, true, 'auto margin clears the logo and firm name');
  const docx = await make(-1417);
  const first = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
  assert.equal(first.ok, false);
  assert.equal(first.code, 'layout_warnings', `letterhead logo expected layout_warnings, got ${first.code}: ${first.reason}`);
  assert.ok(first.warningFingerprint);
  const confirmed = await exportCleanDocxToPdf(docx, {
    timestamp: FIXED_TIMESTAMP,
    confirmWarningsFingerprint: first.warningFingerprint,
  });
  assert.equal(confirmed.ok, true, 'letterhead logo confirmed retry must succeed');
});

test('R6c-E3 (Blocker 2 / d1 F2/F5/F7, d2 H2/H3/H8, d3 K1/K2) field-only paragraphs with empty, non-numeric, or long wrapping cached results export ok', async () => {
  const cases: Array<[string, string]> = [
    ['F2 DATE empty cached', P('Wstęp.') + FLD('DATE', '') + FILL(2)],
    ['F5 PAGEREF error cached', P('Patrz strona:') + FLD('PAGEREF _Brak \\h', 'Błąd! Nie zdefiniowano zakładki.') + FILL(2)],
    [
      'F7 DATE long wrapping cached',
      FLD('DATE', 'poniedziałek, 8 grudnia 2026 roku, godzina dwunasta zero zero, czas środkowoeuropejski, Warszawa, Polska, Europa') +
        FILL(2),
    ],
    ['H2 SEQ \\* ALPHABETIC "A"', P('Wstęp.') + FLD('SEQ Zal \\* ALPHABETIC', 'A') + FILL(2)],
    ['H3 SEQ empty cached', P('Wstęp.') + FLD('SEQ Zal', '') + FILL(2)],
    ['H8 CREATEDATE empty + DATE filled', FLD('CREATEDATE', '') + FLD('DATE', '8.12.2026') + FILL(2)],
    ['K1 fldSimple DATE no child', P('Wstęp.') + '<w:p><w:fldSimple w:instr=" DATE \\@ &quot;d.MM.yyyy&quot; "/></w:p>' + FILL(2)],
    ['K2 fldSimple SEQ no child', P('Wstęp.') + '<w:p><w:fldSimple w:instr=" SEQ Tabela "/></w:p>' + FILL(2)],
  ];

  for (const [label, body] of cases) {
    const docx = await buildSectionsDocx([{ body }], {});
    const res = await exportCleanDocxToPdf(docx, { timestamp: FIXED_TIMESTAMP });
    assert.equal(res.ok, true, `${label}: expected ok=true, got ${!res.ok ? `${res.code}: ${res.reason}` : 'ok'}`);
  }
});

test('a live clock field with a long cache cannot absorb a missing literal paragraph', async () => {
  for (const kind of ['DATE', 'TIME']) {
    const field = FLD(kind, 'Wartość zapisana w edytorze przed ponownym przeliczeniem pola daty lub czasu.');
    const docx = await buildSectionsDocx([{ body: field + FILL(2) }], {});
    const short = await buildSectionsDocx([{ body: field + FILL(1) }], {});
    const options = { timestamp: FIXED_TIMESTAMP };
    assert.equal((await exportCleanDocxToPdf(docx, options)).ok, true);
    const check = await verifyPdfExport(docx, await renderPdfBytes(short), { unencodable: [], unsupported: [] }, options);
    assert.equal(check.ok, false);
    assert.equal(check.code, 'incomplete_text');
    assert.match(check.reason, /F1 Akapit/);
  }
});

test('R6c-E4 (Nits) T3/T4 quote the dropped literal paragraph and multi-section M3, M4, G56, G-sp0 export ok', async () => {
  // T3: PAGE-only para + P("1") with P("1") dropped -> must quote „1”, not „[pole PAGE]”
  const t3Full = await buildSectionsDocx([{ body: P('Akapit A.') + FLD('PAGE', '1') + P('1') + P('Akapit B.') }], {});
  const t3Lossy = await buildSectionsDocx([{ body: P('Akapit A.') + FLD('PAGE', '1') + P('Akapit B.') }], {});
  const t3Check = await verifyPdfExport(t3Full, await renderPdfBytes(t3Lossy), { unencodable: [], unsupported: [] });
  assert.equal(t3Check.ok, false);
  assert.equal(t3Check.code, 'incomplete_text');
  assert.equal(
    t3Check.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („1”). Plik PDF nie został zapisany.',
  );

  // T4: DATE-only para + P("8 grudnia 2026") with P("8 grudnia 2026") dropped -> must quote „8 grudnia 2026”
  const t4Full = await buildSectionsDocx(
    [{ body: P('Akapit A.') + FLD('DATE \\@ "d MMMM yyyy"', '8 grudnia 2026') + P('8 grudnia 2026') + P('Akapit B.') }],
    {},
  );
  const t4Lossy = await buildSectionsDocx(
    [{ body: P('Akapit A.') + FLD('DATE \\@ "d MMMM yyyy"', '8 grudnia 2026') + P('Akapit B.') }],
    {},
  );
  const t4Check = await verifyPdfExport(t4Full, await renderPdfBytes(t4Lossy), { unencodable: [], unsupported: [] });
  assert.equal(t4Check.ok, false);
  assert.equal(t4Check.code, 'incomplete_text');
  assert.equal(
    t4Check.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („8 grudnia 2026”). Plik PDF nie został zapisany.',
  );

  // Multi-section M3, M4, G56, G-sp0
  const T = 'UMOWA NR 7/2026 O ŚWIADCZENIE USŁUG';
  const Z = 'ZAŁĄCZNIK NR 1 DO UMOWY';
  const big = (t: string, sz: number, extra = '') =>
    `<w:p><w:pPr>${extra}<w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="${sz}"/></w:rPr><w:t>${esc(t)}</w:t></w:r></w:p>`;
  const s1 = (body: string): SectionSpec => ({ body, refs: [['header', 'default', 'header1']] });

  const m3 = await buildSectionsDocx(
    [s1(FILL(2) + P(Z) + FILL(2, 'K')), { body: FILL(3, 'G'), top: 4000, refs: [['header', 'default', 'header2']] }],
    { header1: P(T), header2: P(Z) },
  );
  assert.equal((await exportCleanDocxToPdf(m3, { timestamp: FIXED_TIMESTAMP })).ok, true, 'M3 must export ok');

  const m4 = await buildSectionsDocx(
    [s1(FILL(3)), { body: P(Z) + FILL(3, 'G') + BR + FILL(2, 'H'), titlePg: true, refs: [['header', 'default', 'header2']] }],
    { header1: P(T), header2: EMPTY_P + EMPTY_P + EMPTY_P + P(Z) },
  );
  const m4First = await exportCleanDocxToPdf(m4, { timestamp: FIXED_TIMESTAMP });
  assert.notEqual(!m4First.ok ? m4First.code : 'ok', 'incomplete_text', `M4 must not fail Guard 1: ${!m4First.ok ? m4First.reason : 'ok'}`);

  const g56 = await buildSectionsDocx(
    [s1(FILL(3)), { body: big(Z, 56) + FILL(3, 'G') + BR + FILL(2, 'H'), titlePg: true, refs: [['header', 'default', 'header2']] }],
    { header1: P('Umowa'), header2: P(Z) },
  );
  assert.equal((await exportCleanDocxToPdf(g56, { timestamp: FIXED_TIMESTAMP })).ok, true, 'G56 must export ok');

  const gSp0 = await buildSectionsDocx(
    [
      s1(FILL(3)),
      {
        body: big(Z, 40, '<w:spacing w:before="0" w:line="240" w:lineRule="auto"/>') + FILL(3, 'G') + BR + FILL(2, 'H'),
        titlePg: true,
        refs: [['header', 'default', 'header2']],
      },
    ],
    { header1: P('Umowa'), header2: P(Z) },
  );
  assert.equal((await exportCleanDocxToPdf(gSp0, { timestamp: FIXED_TIMESTAMP })).ok, true, 'G-sp0 must export ok');
});
