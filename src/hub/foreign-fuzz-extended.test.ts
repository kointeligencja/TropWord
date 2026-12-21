/**
 * Extended adversarial fuzz for foreign markup: table revisions, revisions with no author,
 * comments that have only initials, nested revisions by the same author, and footer_custom.xml.
 * npm test runs a short subset. npm run test:fuzz runs the full set.
 * Synthetic data only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { getStructuredSnapshot } from '../core/editor-adapter';
import { FolioEngineSession } from '../core/folio-engine-session';
import { validateProposeEdit } from '../core/anchor-validator';
import {
  canonicalForeignXmlIn,
  serializeScope,
  withDeclarationsOf,
  collectForeignElements,
  describeForeignInvariantViolation,
  readForeignPackageParts,
} from '../core/foreign-invariant';
import { foreignChangeKeys, parseDocxBuffer, serializeModelToDocxBuffer } from '../core/docx-model';
import { unescapeXml } from '../core/xml-text';
import type { ForeignChangeKey } from '../core/docx-model';
import { decodeXmlBytes } from '../core/xml-text';
import { indexXmlElements, type XmlElementSpan } from '../core/xml-spans';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { ENGINES } from '../../tests/acceptance/helpers';
import type { EngineKind } from '../../tests/helpers/engines';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const ns = `xmlns:w="${W}"`;
const lawyer = 'r.pr. Jan Kowalski';
const foreign = 'Anna Nowak';
const ownAuthors = new Set(['Asystent', lawyer]);

const SEED_COUNT = Number(process.env.LEX_FUZZ_SEEDS ?? 40);
const OPS_PER_SEED = Number(process.env.LEX_FUZZ_OPS ?? 15);

function random(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    return state / 4294967296;
  };
}

function pick<T>(rng: () => number, items: readonly T[]): T {
  return items[Math.floor(rng() * items.length)]!;
}

function attr(tag: string, name: string): string | undefined {
  const esc = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = tag.match(new RegExp(`(?:^|\\s)${esc}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`));
  return m ? unescapeXml(m[1] ?? m[2]) : undefined;
}

const revisionElementRx = /^w:(?:ins|del|moveFrom|moveTo|\w+PrChange|tblGridChange|cellIns|cellDel|cellMerge|numberingChange|customXml(?:Ins|Del|MoveFrom|MoveTo)RangeStart|move(?:From|To)RangeStart)$/;
const commentMarkerRx = /^w:comment(?:RangeStart|RangeEnd|Reference)$/;

interface StrictElement {
  part: string;
  name: string;
  author: string | undefined; // undefined means authorless
  revisionId?: string;
  outerXml: string;
  namespaces: string;
  kind: 'authored' | 'authorless' | 'comment-marker';
  coveredBy: ForeignChangeKey[];
}

async function readAllXmlParts(bytes: Uint8Array | Buffer): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = new Map<string, string>();
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/\.(xml|rels)$/i.test(entry.name)) continue;
    parts.set(entry.name, decodeXmlBytes(await entry.async('uint8array'), false));
  }
  return parts;
}

function collectStrictProtectedElements(parts: ReadonlyMap<string, string>): StrictElement[] {
  const found: StrictElement[] = [];
  const foreignCommentIds = new Map<string, string | undefined>();
  for (const [part, xml] of parts) {
    if (!part.endsWith('.xml')) continue;
    const visit = (el: XmlElementSpan, coveredBy: ForeignChangeKey[], scope: ReadonlyMap<string, string>) => {
      const open = xml.slice(el.start, el.openEnd);
      const author = attr(open, 'w:author') ?? attr(open, 'w15:author') ?? attr(open, 'w16cex:author');
      const revisionId = attr(open, 'w:id');
      let nextCovered = coveredBy;
      if (author !== undefined && !ownAuthors.has(author)) {
        found.push({ part, name: el.name, author, revisionId, outerXml: xml.slice(el.start, el.end), namespaces: serializeScope(scope), kind: 'authored', coveredBy });
        if (revisionId) nextCovered = [...coveredBy, { part, name: el.name, revisionId, author }];
        if (el.name === 'w:comment' && revisionId) foreignCommentIds.set(revisionId, author);
      } else if (author === undefined && (revisionElementRx.test(el.name) || el.name === 'w:comment')) {
        found.push({ part, name: el.name, author: undefined, revisionId, outerXml: xml.slice(el.start, el.end), namespaces: serializeScope(scope), kind: 'authorless', coveredBy });
        if (el.name === 'w:comment' && revisionId) foreignCommentIds.set(revisionId, undefined);
      }
      const inner = withDeclarationsOf(scope, open);
      el.children.forEach((child) => visit(child, nextCovered, inner));
    };
    indexXmlElements(xml).forEach((el) => visit(el, [], new Map()));
  }
  if (foreignCommentIds.size > 0) {
    for (const [part, xml] of parts) {
      if (!part.endsWith('.xml')) continue;
      const visit = (el: XmlElementSpan, scope: ReadonlyMap<string, string>) => {
        const open = xml.slice(el.start, el.openEnd);
        if (commentMarkerRx.test(el.name)) {
          const cid = attr(open, 'w:id');
          if (cid && foreignCommentIds.has(cid)) {
            found.push({
              part,
              name: el.name,
              author: foreignCommentIds.get(cid),
              revisionId: cid,
              outerXml: xml.slice(el.start, el.end),
              namespaces: serializeScope(scope),
              kind: 'comment-marker',
              coveredBy: [],
            });
          }
        }
        const inner = withDeclarationsOf(scope, open);
        el.children.forEach((child) => visit(child, inner));
      };
      indexXmlElements(xml).forEach((el) => visit(el, new Map()));
    }
  }
  return found;
}

function checkStrictOracle(
  before: StrictElement[],
  after: StrictElement[],
  resolved: readonly ForeignChangeKey[],
  dropComments: boolean,
  allowAddedCopies: boolean,
  canonical: boolean,
): { reason: string; element: StrictElement } | null {
  const isCommentMat = (e: StrictElement) =>
    e.kind === 'comment-marker' || e.name === 'w:comment' || /\/comments/i.test(e.part);
  const keyMatches = (e: StrictElement, k: ForeignChangeKey) =>
    e.part === k.part && e.name === k.name && e.revisionId === k.revisionId && e.author === k.author;
  const resolvedContainers = !canonical
    ? []
    : before
        .filter((e) => e.kind === 'authored' && resolved.some((k) => keyMatches(e, k)))
        .flatMap((e) => e.coveredBy.slice(-1).filter((up) => up.name === 'w:ins' || up.name === 'w:del'));
  const isDirectlyResolved = (e: StrictElement) => {
    if (e.kind !== 'authored' || e.revisionId === undefined || e.author === undefined) return false;
    if (resolved.some((k) => keyMatches(e, k))) return true;
    if (canonical && (e.name === 'w:ins' || e.name === 'w:del')) {
      if (e.coveredBy.some((up) => resolved.some((k) => k.part === up.part && k.name === up.name && k.revisionId === up.revisionId && k.author === up.author))) {
        return true;
      }
      if (resolvedContainers.some((k) => keyMatches(e, k))) {
        return true;
      }
    }
    return false;
  };

  const bag = (items: StrictElement[]) => {
    const m = new Map<string, { count: number; sample: StrictElement }>();
    for (const e of items) {
      if (dropComments && isCommentMat(e)) continue;
      if (isDirectlyResolved(e)) continue;
      const key = `${e.part}\0${canonical ? canonicalForeignXmlIn(e.outerXml, e.namespaces) : e.outerXml}`;
      const row = m.get(key);
      if (row) row.count += 1;
      else m.set(key, { count: 1, sample: e });
    }
    return m;
  };
  const left = bag(before);
  const right = bag(after);
  for (const [key, { count, sample }] of left) {
    const afterCount = right.get(key)?.count ?? 0;
    const ok = allowAddedCopies ? afterCount >= count : afterCount === count;
    if (!ok) {
      const cat =
        sample.kind === 'authorless'
          ? 'authorless-altered'
          : !/^word\/(?:document|people|comments|commentsExtended|commentsIds|commentsExtensible|footnotes|endnotes|header\d*|footer\d*)\.xml$/i.test(sample.part)
            ? 'uncollected-part-altered'
            : 'nested-or-foreign-altered';
      return { reason: `${cat}:${sample.part}:${sample.name}:before=${count},after=${afterCount}`, element: sample };
    }
  }
  return null;
}

test('O9 compares inherited binding URIs and preserves foreign comment text', () => {
  const elements = (uri: string, value: string) => collectStrictProtectedElements(new Map([
    ['word/comments.xml', `<w:comments ${ns} xmlns:f="${uri}"><w:comment w:author="Anna" w:id="7" f:pointAnchor="1"><w:p><w:r><w:t>${value}</w:t></w:r></w:p></w:comment></w:comments>`],
  ]));
  const before = elements('urn:stella:folio', 'A');
  assert.equal(before.length, 1);
  const check = (uri: string, text: string) => checkStrictOracle(before, elements(uri, text), [], false, false, true);
  assert.equal(check('urn:stella:folio', 'A'), null);
  assert.ok(check('urn:other', 'A'));
  assert.ok(check('urn:stella:folio', 'B'));
});

function buildFragments(rng: () => number, idGen: { n: number }): string[] {
  const own = rng() < 0.5 ? 'Asystent' : lawyer;
  const id = () => String(idGen.n++);
  const pieces = [
    '<w:r><w:t>Zwykły tekst </w:t></w:r>',
    '<w:r><w:rPr><w:i/></w:rPr><w:t>Kursywa </w:t></w:r>',
    `<w:ins w:id="${id()}" w:author="${own}" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Własne </w:t></w:r></w:ins>`,
    `<w:del w:id="${id()}" w:author="${own}" w:date="2026-01-01T10:00:00Z"><w:r><w:delText>Skreślone</w:delText></w:r></w:del>`,
    `<w:ins w:id="${id()}" w:author="${foreign}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Cudze </w:t></w:r></w:ins>`,
    `<w:del w:id="${id()}" w:author="${foreign}" w:date="2026-01-02T10:00:00Z"><w:r><w:delText>CudzeSkreślenie</w:delText></w:r></w:del>`,
    `<w:moveFrom w:id="${id()}" w:author="${foreign}"><w:r><w:delText>Przeniesione</w:delText></w:r></w:moveFrom>`,
    `<w:moveTo w:id="${id()}" w:author="${foreign}"><w:r><w:t>Przeniesione</w:t></w:r></w:moveTo>`,
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="${id()}" w:author="${foreign}" w:date="2026-01-02T11:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Format </w:t></w:r>`,
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="${id()}"><w:rPr><w:u w:val="single"/></w:rPr></w:rPrChange></w:rPr><w:t>BezAutoraFmt </w:t></w:r>`,
    `<w:ins w:id="${id()}"><w:r><w:t>BezAutoraWst </w:t></w:r></w:ins>`,
    `<w:ins w:id="${id()}" w:author="${own}"><w:r><w:t>OsłonaBezAut </w:t></w:r><w:del w:id="${id()}"><w:r><w:delText>UkryteBezAut</w:delText></w:r></w:del></w:ins>`,
    `<w:ins w:id="${id()}" w:author="${foreign}"><w:r><w:t>ZagnieżdżoneAnny </w:t></w:r><w:del w:id="${id()}" w:author="${foreign}"><w:r><w:delText>SkreslenieAnny</w:delText></w:r></w:del></w:ins>`,
    `<w:ins w:id="${id()}" w:author="${own}"><w:r><w:t>Osłona </w:t></w:r><w:del w:id="${id()}" w:author="${foreign}"><w:r><w:delText>WŚrodku</w:delText></w:r></w:del></w:ins>`,
    `<w:commentRangeStart w:id="7"/><w:r><w:t>Komentarz </w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>`,
    '<w:bookmarkStart w:id="8" w:name="zakladka"/><w:r><w:t>Zakładka </w:t></w:r><w:bookmarkEnd w:id="8"/>',
    '<w:fldSimple w:instr=" DATE "><w:r><w:t>Data</w:t></w:r></w:fldSimple>',
    '<w:hyperlink w:anchor="zakladka"><w:r><w:t>Łącze</w:t></w:r></w:hyperlink>',
    '<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent><w:r><w:t>Kontrolka</w:t></w:r></w:sdtContent></w:sdt>',
  ];
  // Pick a random subset of 6..10 fragments per paragraph for variety and speed
  for (let i = pieces.length - 1; i > 0; i -= 1) {
    const j = Math.floor(rng() * (i + 1));
    [pieces[i], pieces[j]] = [pieces[j]!, pieces[i]!];
  }
  return pieces.slice(0, 6 + Math.floor(rng() * 5));
}

function generateDocument(seed: number): Record<string, string> {
  const rng = random(seed);
  const idGen = { n: 20 };
  const id = () => String(idGen.n++);

  const p1Pieces = buildFragments(rng, idGen);
  const cellPieces = buildFragments(rng, idGen).slice(0, 4);
  const footerPieces = buildFragments(rng, idGen).slice(0, 3);

  const pPrForeign = rng() < 0.5
    ? `<w:pPr><w:pPrChange w:id="${id()}" w:author="${foreign}" w:date="2026-01-03T10:00:00Z"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr>`
    : `<w:pPr><w:pPrChange w:id="${id()}"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr>`;

  const marked = `<w:p><w:pPr><w:rPr><w:del w:id="${id()}" w:author="Asystent" w:date="2026-01-03T10:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Akapit ze znakiem</w:t></w:r></w:p>`;
  const plainP = `<w:p><w:r><w:t>Zwykły akapit umowy z kwotą 1000 PLN i terminem 14 dni.</w:t></w:r></w:p>`;

  // Table with structural revisions (foreign & authorless)
  const tblPrRev = rng() < 0.5
    ? `<w:tblPrChange w:id="${id()}" w:author="${foreign}" w:date="2026-01-02T10:00:00Z"><w:tblPr w:rsidR="00AA11BB"/></w:tblPrChange>`
    : `<w:tblPrChange w:id="${id()}"><w:tblPr/></w:tblPrChange>`;
  const trPrRev = rng() < 0.5
    ? `<w:trPrChange w:id="${id()}" w:author="${foreign}"><w:trPr/></w:trPrChange><w:ins w:id="${id()}" w:author="${foreign}"/>`
    : `<w:trPrChange w:id="${id()}"><w:trPr/></w:trPrChange>`;
  const tcPrRev = pick(rng, [
    `<w:tcPrChange w:id="${id()}" w:author="${foreign}"><w:tcPr/></w:tcPrChange><w:cellIns w:id="${id()}" w:author="${foreign}"/>`,
    `<w:tcPrChange w:id="${id()}" w:author="${foreign}"><w:tcPr/></w:tcPrChange><w:cellDel w:id="${id()}" w:author="${foreign}"/>`,
    `<w:tcPrChange w:id="${id()}" w:author="${foreign}"><w:tcPr/></w:tcPrChange><w:cellMerge w:id="${id()}" w:author="${foreign}"/>`,
    `<w:tcPrChange w:id="${id()}"><w:tcPr/></w:tcPrChange><w:cellIns w:id="${id()}"/>`,
  ]);
  const tableXml =
    `<w:tbl><w:tblPr>${tblPrRev}</w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="4000"/><w:tblGridChange w:id="${id()}" w:author="${foreign}"><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange></w:tblGrid>` +
    `<w:tr><w:trPr>${trPrRev}</w:trPr><w:tc><w:tcPr>${tcPrRev}</w:tcPr><w:p>${cellPieces.join('')}</w:p></w:tc></w:tr></w:tbl>`;

  const body = `<w:p>${pPrForeign}${p1Pieces.join('')}</w:p>${marked}${plainP}${tableXml}`;

  const useAuthorlessComment = rng() < 0.35;
  const commentAttrs = useAuthorlessComment
    ? `w:id="7" w:initials="AN" w:date="2026-01-02T12:00:00Z"`
    : `w:id="7" w:author="${foreign}" w:date="2026-01-02T12:00:00Z" w:initials="AN"`;
  const comments = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${ns}><w:comment ${commentAttrs}><w:p><w:r><w:t>Uwaga recenzenta</w:t></w:r></w:p></w:comment></w:comments>`;

  const files: Record<string, string> = {
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`,
    'word/comments.xml': comments,
    'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${ns}><w:p>${footerPieces.join('')}</w:p></w:ftr>`,
  };
  if (rng() < 0.2) {
    files['word/footer_custom.xml'] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${ns}><w:p><w:ins w:id="${id()}" w:author="Asystent"><w:commentRangeStart w:id="7"/><w:r><w:t>StopkaCustom</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:ins></w:p></w:ftr>`;
  }
  return files;
}

function packageBytes(dir: string, fileName: string): Buffer {
  const working = path.join(dir, fileName.replace(/\.docx$/i, '.asystent.docx'));
  return fs.readFileSync(fs.existsSync(working) ? working : path.join(dir, fileName));
}

function assertWellFormed(xml: string): string | null {
  try {
    const parser = new SaxesParser({ xmlns: true });
    parser.write(xml).close();
    return null;
  } catch (e) {
    return String(e);
  }
}

interface FailureRecord {
  seed: number;
  step: number;
  operation: string;
  kind: string;
  detail: string;
}

/**
 * T-31 (R5): the random run on folio. Folio rewrites the
 * paragraph it edits and the comment parts (it adds w14:paraId, namespace declarations), so on folio the oracles compare
 * the canonical form of a foreign element (without w:id, dates, rsid; the guard of src/core/foreign-invariant.ts) and
 * refusing is allowed, a silent change is not.
 */
export async function runExtendedForeignFuzz(engine: EngineKind = 'folio') {
  const canonical = true;
  const startMs = Date.now();
  const ops = [
    'edit',
    'insert',
    'comment',
    'typography',
    'resolve_accept',
    'resolve_reject',
    'accept_all',
    'reject_all',
    'resolve_comment',
    'save_working_copy',
    'redline',
    'clean',
  ] as const;

  let totalOps = 0;
  let appliedOps = 0;
  let refusedOps = 0;
  let productGuardViolations = 0;
  let strictOracleViolations = 0;
  let xmlMalformedCount = 0;
  let anchorMismatchCount = 0;
  let rollbackFailures = 0;

  const byCategory = new Map<string, { count: number; sample: FailureRecord }>();
  const opCounts = new Map<string, { total: number; applied: number; refused: number }>();

  for (let seed = 1; seed <= SEED_COUNT; seed += 1) {
    const rng = random(seed + 50000);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-nfuzz-'));
    const fileName = `fuzz-${seed}.docx`;
    const sessionPath = path.join(dir, `fuzz-${seed}.asystent.session.json`);
    try {
      const files = generateDocument(seed);
      const zip = new JSZip();
      for (const [k, v] of Object.entries(files)) zip.file(k, v);
      fs.writeFileSync(path.join(dir, fileName), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));

      const hub = new LexDocxHubService(dir, lawyer);
      const opened = await hub.openDocument(fileName);

      for (let step = 0; step < OPS_PER_SEED; step += 1) {
        totalOps += 1;
        const operation = pick(rng, ops);
        const stat = opCounts.get(operation) ?? { total: 0, applied: 0, refused: 0 };
        stat.total += 1;
        opCounts.set(operation, stat);

        const before = packageBytes(dir, fileName);
        const beforeSidecar = fs.existsSync(sessionPath) ? fs.readFileSync(sessionPath, 'utf8') : null;
        const beforeFiles = new Set(fs.readdirSync(dir));
        const currentModel = hub.getDocument(opened.docId) ?? opened.model;
        const snapshot = await getStructuredSnapshot(currentModel);
        const nonEmptyAnchors = snapshot.anchors.filter((a) => a.visibleText.trim().length > 3);
        const anchor = nonEmptyAnchors.length ? pick(rng, nonEmptyAnchors) : snapshot.anchors[0];

        let refused = false;
        let keys: ForeignChangeKey[] = [];
        let outputPath: string | undefined;

        try {
          if (operation === 'edit' && anchor) {
            const trimmed = anchor.visibleText.trim();
            const oldText = trimmed.slice(0, Math.min(5, trimmed.length));
            const res = (await hub.executeMcpTool('propose_edit', {
              docId: opened.docId,
              anchorId: anchor.anchorId,
              oldText,
              newText: 'Zapis',
              reason: 'Próba fuzz',
            })) as { status?: string };
            refused = res.status === 'rejected';
          } else if (operation === 'insert' && anchor) {
            const topBlocks = currentModel.blocks.map((b) => (b.kind === 'paragraph' ? b.anchorId : b.tableId));
            const res = (await hub.executeMcpTool('propose_insert_paragraph', {
              docId: opened.docId,
              afterAnchorId: pick(rng, topBlocks),
              text: `Klauzula próbna ${seed}_${step}`,
              reason: 'Próba fuzz',
            })) as { status?: string };
            refused = res.status === 'rejected';
          } else if (operation === 'comment' && anchor) {
            const q = anchor.visibleText.trim().slice(0, 8) || anchor.visibleText.slice(0, 4);
            const res = (await hub.executeMcpTool('propose_comment', {
              docId: opened.docId,
              anchorId: anchor.anchorId,
              quote: q,
              body: 'Uwaga fuzz',
              category: 'question',
            })) as { status?: string };
            refused = res.status === 'rejected';
          } else if (operation === 'typography') {
            const res = (await hub.executeMcpTool('apply_typography', {
              docId: opened.docId,
              scope: 'new_changes_only',
            })) as { status?: string };
            refused = res.status === 'rejected';
          } else if ((operation === 'resolve_accept' || operation === 'resolve_reject') && snapshot.trackedChanges.length > 0) {
            const change = pick(rng, snapshot.trackedChanges);
            const collectKeysFor = (id: string): ForeignChangeKey[] => {
              const out = foreignChangeKeys(currentModel, [id]);
              // R2h / R-TC-FIX: single-change resolve on folio can legitimately resolve a nested revision
              // (`nested:<anchor>:w:(ins|del|moveFrom|moveTo):<w:id>:<hash>`), whose key ooxml's foreignChangeKeys omits.
              const nestedMatch = /^nested:[^:]+:(w:(?:ins|del|moveFrom|moveTo)):(\d+):/.exec(id);
              const author = snapshot.trackedChanges.find((c) => c.changeId === id)?.author ?? change.author;
              if (nestedMatch && author) {
                out.push({ part: 'word/document.xml', name: nestedMatch[1], revisionId: nestedMatch[2], author });
              }
              // R5b-E (E1): folio names a related paragraph-mark revision `chg_<w:id>` while snapshot lists it as `part:word/document.xml:w:(ins|del):<w:id>`.
              const markNum = /^chg_(\d+)$/.exec(id)?.[1];
              if (markNum && out.length === 0) {
                const markChange = snapshot.trackedChanges.find((c) =>
                  new RegExp(`^part:word/document\\.xml:w:(?:ins|del):${markNum}$`).test(c.changeId),
                );
                const markMatch = markChange && /^part:word\/document\.xml:(w:(?:ins|del)):(\d+)$/.exec(markChange.changeId);
                if (markChange && markMatch) {
                  out.push({ part: 'word/document.xml', name: markMatch[1], revisionId: markMatch[2], author: markChange.author });
                }
              }
              return out;
            };
            keys = collectKeysFor(change.changeId);
            const res = await hub.resolveChange(
              opened.docId,
              change.changeId,
              operation === 'resolve_accept' ? 'accept' : 'reject'
            );
            for (const rel of res.result.relatedChangeIds ?? []) keys.push(...collectKeysFor(rel));
            refused = res.result.status === 'rejected';
          } else if (operation === 'accept_all' || operation === 'reject_all') {
            const targetAuthor = pick(rng, ['Asystent', foreign, lawyer]);
            const ids = snapshot.trackedChanges.filter((c) => c.author === targetAuthor).map((c) => c.changeId);
            keys = foreignChangeKeys(currentModel, ids);
            if (engine === 'folio') {
              // R2h: folio also resolves nested w:ins/w:del/w:moveFrom/w:moveTo authored by targetAuthor,
              // which getStructuredSnapshot does not list separately.
              const docXml = decodeXmlBytes(
                await (await JSZip.loadAsync(before)).file('word/document.xml')!.async('uint8array'),
                false,
              );
              const seen = new Set(keys.map((k) => `${k.part}:${k.name}:${k.revisionId}:${k.author}`));
              const visit = (el: XmlElementSpan) => {
                if (/^w:(?:ins|del|moveFrom|moveTo)$/.test(el.name)) {
                  const open = docXml.slice(el.start, el.openEnd);
                  const author = attr(open, 'w:author');
                  const revisionId = attr(open, 'w:id');
                  if (author === targetAuthor && revisionId) {
                    const sig = `word/document.xml:${el.name}:${revisionId}:${author}`;
                    if (!seen.has(sig)) {
                      seen.add(sig);
                      keys.push({ part: 'word/document.xml', name: el.name, revisionId, author });
                    }
                  }
                }
                el.children.forEach(visit);
              };
              indexXmlElements(docXml).forEach(visit);
            }
            const res =
              operation === 'accept_all'
                ? await hub.acceptAllChanges(opened.docId, targetAuthor)
                : await hub.rejectAllChanges(opened.docId, targetAuthor);
            const count = 'acceptedCount' in res ? res.acceptedCount : res.rejectedCount;
            refused = count === 0;
          } else if (operation === 'resolve_comment' && snapshot.comments.length > 0) {
            const c = pick(rng, snapshot.comments);
            await hub.resolveCommentThread(opened.docId, c.id, !c.resolved);
          } else if (operation === 'save_working_copy') {
            const res = (await hub.executeMcpTool('save_working_copy', { docId: opened.docId })) as { status?: string };
            refused = res.status === 'rejected';
          } else if (operation === 'redline' || operation === 'clean') {
            outputPath = path.join(dir, fileName.replace(/\.docx$/i, operation === 'redline' ? '.klient.docx' : '.final.docx'));
            await hub.exportForClient(opened.docId, operation);
          } else {
            refused = true;
          }
        } catch {
          refused = true;
        }

        const after = packageBytes(dir, fileName);
        const afterSidecar = fs.existsSync(sessionPath) ? fs.readFileSync(sessionPath, 'utf8') : null;
        const wroteExport = fs.readdirSync(dir).some((n) => !beforeFiles.has(n) && n.endsWith('.docx'));

        if (refused) {
          refusedOps += 1;
          stat.refused += 1;
          if (!before.equals(after) || beforeSidecar !== afterSidecar || wroteExport) {
            rollbackFailures += 1;
            const cat = 'rollback-failure';
            if (!byCategory.has(cat)) {
              byCategory.set(cat, {
                count: 0,
                sample: {
                  seed,
                  step,
                  operation,
                  kind: cat,
                  detail: `bytesSame=${before.equals(after)} sidecarSame=${beforeSidecar === afterSidecar} wroteExport=${wroteExport}`,
                },
              });
            }
            byCategory.get(cat)!.count += 1;
          }
          continue;
        }

        appliedOps += 1;
        stat.applied += 1;
        const compared = outputPath && fs.existsSync(outputPath) ? fs.readFileSync(outputPath) : after;

        // 1. Check product foreign-invariant
        const beforePartsProd = await readForeignPackageParts(before);
        const afterPartsProd = await readForeignPackageParts(compared);
        const prodViolation = describeForeignInvariantViolation(
          collectForeignElements(beforePartsProd, ownAuthors),
          collectForeignElements(afterPartsProd, ownAuthors),
          keys,
          { dropComments: operation === 'clean', allowAddedCopies: operation === 'redline', canonical }
        );
        if (prodViolation) {
          productGuardViolations += 1;
          const cat = 'product-guard-violation';
          if (!byCategory.has(cat)) {
            byCategory.set(cat, { count: 0, sample: { seed, step, operation, kind: cat, detail: prodViolation } });
          }
          byCategory.get(cat)!.count += 1;
        }

        // 2. Check strict oracle across ALL XML parts (authorless, uncollected parts, nested same-author)
        const allBefore = await readAllXmlParts(before);
        const allAfter = await readAllXmlParts(compared);
        for (const [partName, xml] of allAfter) {
          const mal = assertWellFormed(xml);
          if (mal) {
            xmlMalformedCount += 1;
            const cat = `xml-malformed:${partName}`;
            if (!byCategory.has(cat)) {
              byCategory.set(cat, { count: 0, sample: { seed, step, operation, kind: cat, detail: mal } });
            }
            byCategory.get(cat)!.count += 1;
          }
        }
        const strictViolation = checkStrictOracle(
          collectStrictProtectedElements(allBefore),
          collectStrictProtectedElements(allAfter),
          keys,
          operation === 'clean',
          operation === 'redline',
          canonical,
        );
        if (strictViolation) {
          strictOracleViolations += 1;
          const cat = `strict:${strictViolation.reason.split(':').slice(0, 3).join(':')}:${operation}`;
          if (!byCategory.has(cat)) {
            byCategory.set(cat, {
              count: 0,
              sample: { seed, step, operation, kind: cat, detail: `${strictViolation.reason} | xml=${strictViolation.element.outerXml.slice(0, 140)}` },
            });
          }
          byCategory.get(cat)!.count += 1;
        }

        // 3. Check anchors on non-export operations
        if (!outputPath) {
          const blockAnchors = opened.model.blocks.map((b) => (b.kind === 'paragraph' ? b.anchorId : b.tableId));
          const parsed = await parseDocxBuffer(compared, { docId: opened.docId, fileName }, blockAnchors);
          const live = await getStructuredSnapshot(opened.model);
          const reread = await getStructuredSnapshot(parsed);
          const livePairs = JSON.stringify(live.anchors.map((a) => [a.anchorId, a.visibleText]));
          const rereadPairs = JSON.stringify(reread.anchors.map((a) => [a.anchorId, a.visibleText]));
          if (livePairs !== rereadPairs) {
            anchorMismatchCount += 1;
            const cat = `anchor-mismatch:${operation}`;
            if (!byCategory.has(cat)) {
              byCategory.set(cat, {
                count: 0,
                sample: { seed, step, operation, kind: cat, detail: `live=${livePairs.slice(0, 180)} vs reread=${rereadPairs.slice(0, 180)}` },
              });
            }
            byCategory.get(cat)!.count += 1;
          }
        }
      }
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }

  const elapsedMs = Date.now() - startMs;
  return {
    seeds: SEED_COUNT,
    opsPerSeed: OPS_PER_SEED,
    totalOps,
    appliedOps,
    refusedOps,
    elapsedMs,
    counters: {
      productGuardViolations,
      strictOracleViolations,
      xmlMalformedCount,
      anchorMismatchCount,
      rollbackFailures,
    },
    opCounts: Object.fromEntries(opCounts),
    failureCategories: [...byCategory.entries()]
      .sort((a, b) => b[1].count - a[1].count)
      .map(([category, { count, sample }]) => ({ category, count, sample })),
  };
}

for (const engine of ENGINES) {
  test(`[${engine}] O9 extended foreign fuzz keeps markup, XML and anchors`, async () => {
    const report = await runExtendedForeignFuzz(engine);
    console.log(`[fuzz ${engine}] ${JSON.stringify({ seeds: report.seeds, opsPerSeed: report.opsPerSeed, totalOps: report.totalOps, appliedOps: report.appliedOps, refusedOps: report.refusedOps, elapsedMs: report.elapsedMs })}`);
    console.log(JSON.stringify(report.failureCategories, null, 2));
    assert.deepEqual(report.counters, {
      productGuardViolations: 0,
      strictOracleViolations: 0,
      xmlMalformedCount: 0,
      anchorMismatchCount: 0,
      rollbackFailures: 0,
    });
  });
}

const openY1 = (bytes: Uint8Array) => FolioEngineSession.open(bytes, {
  docId: 'y1', fileName: 'y1.docx', originalPath: '', workingPath: '', sessionPath: '', originalSha256: '',
  mode: 'review', docRevision: 1, lastCheckpointAt: null,
});

/**
 * folio rewrites the part: it adds the w14 namespace and a paragraph id, and joins neighbouring runs of the same format. Neither changes the order or the format of anything; the rest has to come back exactly.
 */
function withoutFolioNormalisation(xml: string): string {
  let out = xml
    .replace(/ w14:paraId="[0-9A-F]+"/gi, '')
    .replace(/ xmlns:(?:w14|mc)="[^"]*"/g, '')
    .replace(/ mc:Ignorable="w14"/g, '')
    .replace(/ xml:space="preserve"/g, '');
  const join = /(<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>)[^])*<\/w:rPr>)?)((?:(?!<\/w:r>)[^])*)<\/w:r>\1(?!<w:rPr>)/;
  for (let next = out.replace(join, '$1$2'); next !== out; next = out.replace(join, '$1$2')) out = next;
  out = out.replace(/<\/w:t><w:t>/g, '');
  return out;
}

test('Y1 fuzz preserves the order and format of inline elements on acceptance and rejection', async () => {
  const opaque = [
    '<w:footnoteReference w:id="2"/>', '<w:endnoteReference w:id="3"/>',
    '<w:tab/>', '<w:br/>', '<w:cr/>', '<w:sym w:font="Symbol" w:char="F0A7"/>',
    '<w:noBreakHyphen/>', '<w:softHyphen/>',
  ];
  const formats = ['', '<w:rPr><w:b/></w:rPr>', '<w:rPr><w:i/></w:rPr>', '<w:rPr><w:color w:val="183F52"/></w:rPr>'];
  for (let seed = 1; seed <= SEED_COUNT; seed++) {
    const rng = random(0xbadc0de + seed);
    const fragments = opaque.map((_, i) => {
      const format = pick(rng, formats);
      return `<w:r>${format}${pick(rng, opaque)}</w:r><w:r>${format}<w:t>Fragment ${i}.</w:t></w:r>`;
    });
    const at = Math.floor(rng() * fragments.length);
    fragments.splice(at, 0, `<w:r>${pick(rng, formats)}<w:t xml:space="preserve">10%</w:t></w:r>`);
    const original = `<w:document ${ns}><w:body><w:p>${fragments.join('')}</w:p><w:p/></w:body></w:document>`;
    const zip = new JSZip();
    zip.file('word/document.xml', original);
    const source = await (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array' });
    const session = await openY1(source);
    const edit = validateProposeEdit(session.projection, {
      docId: 'y1', anchorId: 'p_001', oldText: '10%', newText: '20%', reason: 'Próba fuzz',
    });
    assert.ok(edit.ok, `seed ${seed}`);
    assert.equal((await session.proposeEdit(edit.command)).status, 'applied', `seed ${seed}`);
    const proposed = await session.serialize();
    for (const action of ['accept', 'reject'] as const) {
      const reopened = await openY1(proposed);
      const snapshot = await reopened.snapshot(lawyer);
      assert.equal(snapshot.trackedChanges.length, 1, `seed ${seed}`);
      const { changeId } = snapshot.trackedChanges[0];
      const result = action === 'accept' ? await reopened.acceptChange(changeId, lawyer)
        : await reopened.rejectChange(changeId, lawyer);
      assert.equal(result.status, 'applied', `seed ${seed}`);
      const saved = await JSZip.loadAsync(await reopened.serialize());
      const actual = await saved.file('word/document.xml')!.async('string');
      assert.equal(
        withoutFolioNormalisation(actual),
        withoutFolioNormalisation(action === 'accept' ? original.replace('10%', '20%') : original),
        `seed ${seed}, ${action}`,
      );
    }
  }
});
