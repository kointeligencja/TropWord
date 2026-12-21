/**
 * Clean .docx -> PDF exporter backed by `@stll/folio-core` (`exportDocxToPdf`) + `@stll/folio-fonts`,
 * protected by the three R6c / R6c-B verification guards:
 *   1. Text completeness (line-aligned, consuming matching): every non-empty paragraph of body,
 *      footnotes, endnotes, and active headers/footers must consume whole consecutive visual line
 *      segments extracted from visible PDF text (no substring matching, no whole-PDF fallback).
 *   2. Unencodable / unsupported glyphs (Polish warning listing characters/elements and naming any
 *      unencodable-only paragraphs; refused without a matching bound `warningFingerprint`).
 *   3. Header/footer overlap with body text: each PDF line is classified by Guard 1 matching into
 *      header, footer, or body; overlap is checked using real PDF bounding boxes on each page;
 *      refused without a matching bound `warningFingerprint`.
 */
import crypto from 'node:crypto';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { extractPdfPages, type ExtractedPdfPage, type PdfTextBox } from './pdf-text-extract';
import {
  buildFontWarning,
  detectMissingPdfFonts,
  DIRECTLY_COVERED_PDF_FONTS,
  formatMissingFontMapping,
  parseFontTableFromDocx,
  resolveBundledReplacement,
  type FontTableEntry,
} from './pdf-fonts';
import type {
  ExportPdfRefusalCode,
  PdfMissingFont,
  PdfUnencodableChar,
  PdfUnsupportedItem,
} from './types';

export { buildFontWarning, detectMissingPdfFonts, formatMissingFontMapping };

export interface ExportPdfCoreOptions {
  timestamp?: string;
  /** Bound SHA-256 fingerprint of the exact warning set previously shown to the lawyer. */
  confirmWarningsFingerprint?: string;
}

export interface PdfEngineDiagnostics {
  unencodable: ReadonlyArray<{
    codePoint: number;
    family: string;
    weight: number;
    italic: boolean;
  }>;
  unsupported: ReadonlyArray<{
    construct: string;
    pageIndex: number;
    detail: string;
  }>;
}

export type PdfCoreResult =
  | {
      ok: true;
      bytes: Uint8Array;
      pageCount: number;
      warnings: string[];
      unencodable: PdfUnencodableChar[];
      unsupported: PdfUnsupportedItem[];
      overlapPages: number[];
      missingFonts: PdfMissingFont[];
    }
  | {
      ok: false;
      code: Extract<
        ExportPdfRefusalCode,
        | 'incomplete_text'
        | 'glyph_warnings'
        | 'layout_warnings'
        | 'font_warnings'
        | 'export_warnings'
        | 'stale_warning_confirmation'
        | 'pdf_engine_failed'
      >;
      reason: string;
      warnings?: string[];
      glyphWarning?: string;
      layoutWarning?: string;
      fontWarning?: string;
      warningFingerprint?: string;
      requiresGlyphConfirmation?: boolean;
      requiresLayoutConfirmation?: boolean;
      requiresFontConfirmation?: boolean;
      missingParagraphCount?: number;
      missingParagraphQuotes?: string[];
      unencodable?: PdfUnencodableChar[];
      unsupported?: PdfUnsupportedItem[];
      overlapPages?: number[];
      missingFonts?: PdfMissingFont[];
    };

export type StoryKind = 'body' | 'header' | 'footer' | 'footnote' | 'endnote';

export type ParagraphAtom =
  | { kind: 'text'; value: string }
  | { kind: 'sym'; ch: string; mappedCh?: string }
  | {
      kind: 'dynamic';
      numeric?: boolean;
      allowLowerRoman?: boolean;
      hasNonNumericSwitch?: boolean;
      /** True for fields that folio always renders dynamically even with empty cached result (PAGE, NUMPAGES, w:pgNum). */
      alwaysRendered?: boolean;
      fieldName?: string;
      /** Normalized cached field result extracted from OOXML (empty string when absent/empty). */
      cachedText?: string;
      liveClockText?: string;
    }
  | { kind: 'noteRef' };

export const PDF_CORE_SENTENCES = {
  unreadablePdf: 'Odmowa zapisu PDF: nie udało się odczytać tekstu wygenerowanego pliku PDF. Plik PDF nie został zapisany.',
  staleWarningsChanged:
    'Ostrzeżenia eksportu PDF zmieniły się po potwierdzeniu. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  engineFailed: 'Wystąpił wewnętrzny błąd silnika eksportu PDF. Spróbuj ponownie.',
} as const;

export interface DocxParagraphSpec {
  story: StoryKind;
  partName: string;
  /** For headers/footers, the OOXML reference type (`default`, `first`, `even`). */
  hfType?: 'default' | 'first' | 'even';
  /** For headers/footers, all OOXML reference types bound to this part (e.g. same part used for both first and default). */
  hfTypes?: ReadonlyArray<'default' | 'first' | 'even'>;
  /** For body paragraphs, 0-based `<w:sectPr>` section index in `word/document.xml`. */
  sectionIndex?: number;
  rawText: string;
  /** Ordered atoms (static normalized text, dynamic fields, inline note references). */
  atoms: ParagraphAtom[];
  /** Non-empty normalized static segments (derived from text atoms). */
  segments: string[];
  hasDynamicField: boolean;
  purelyDynamic: boolean;
  /** True when the paragraph has `<w:numPr>` directly or via its style chain. */
  hasAutoNumbering: boolean;
  /** True when this body paragraph is inside a `<w:tblHeader/>` table header row. */
  inTableHeader?: boolean;
  /** Count of empty `<w:p>` elements before the first non-empty paragraph in this header part. */
  hfLeadingEmpty?: number;
  /** Count of empty `<w:p>` elements after the last non-empty paragraph in this footer part. */
  hfTrailingEmpty?: number;
}

export interface SectionInfo {
  sectionIndex: number;
  titlePg: boolean;
  topMarginPt: number;
  bottomMarginPt: number;
  pgNumStart?: number;
  headersByType: Partial<Record<'default' | 'first' | 'even', string>>;
  footersByType: Partial<Record<'default' | 'first' | 'even', string>>;
}

export interface DocxStories {
  body: DocxParagraphSpec[];
  footnotes: DocxParagraphSpec[];
  endnotes: DocxParagraphSpec[];
  headers: DocxParagraphSpec[];
  footers: DocxParagraphSpec[];
  tableHeaders: DocxParagraphSpec[];
  hasTitlePg: boolean;
  hasEvenAndOddHeaders: boolean;
  /** Per-section OOXML metadata (margins, titlePg, active header/footer parts with standard inheritance). */
  sections: SectionInfo[];
  /** Number of `<w:sectPr>` sections in `word/document.xml`. */
  sectionCount: number;
  /** Section top margin from `w:pgMar/@w:top` in points (max across sections if multi-section; OOXML default 72 pt). */
  topMarginPt: number;
  /** Section bottom margin from `w:pgMar/@w:bottom` in points (max across sections if multi-section; OOXML default 72 pt). */
  bottomMarginPt: number;
}

export type PdfLineRole = 'unassigned' | 'body' | 'footnote' | 'endnote' | 'header' | 'footer';

export interface PdfLineSegment {
  id: number;
  pageNumber: number;
  text: string;
  normText: string;
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  fontSizePt: number;
  role: PdfLineRole;
  items: PdfTextBox[];
}

// ---------------------------------------------------------------------------
// Text normalization, quote formatting, Polish construct labels, fingerprints
// ---------------------------------------------------------------------------

/**
 * Strips all whitespace (ASCII space, tab, CR/LF, NBSP, thin spaces, zero-width spaces, soft hyphens)
 * and normalizes Unicode NFC so comparisons are whitespace-insensitive and handle tabs / line wraps.
 */
export function normalizeForPdfMatch(text: string): string {
  // QA R4 (real contracts): letter case is not compared — a title formatted with w:caps (small/all caps) is stored in
  // mixed case but drawn in capitals, which is not missing text.
  return text
    .normalize('NFC')
    .toLocaleLowerCase('pl')
    .replace(/[\s\u00A0\u1680\u2000-\u200D\u202F\u205F\u3000\uFEFF\u00AD]+/g, '')
    .replace(/\u2011/g, '-');
}

function shortenQuote(text: string, maxLen = 60): string {
  const collapsed = text.replace(/\s+/g, ' ').trim();
  if (collapsed.length <= maxLen) return collapsed;
  return `${collapsed.slice(0, maxLen - 1).trimEnd()}…`;
}

function formatCodePointHex(codePoint: number): string {
  return `U+${codePoint.toString(16).toUpperCase().padStart(4, '0')}`;
}

function isPrintableNonPua(codePoint: number): boolean {
  if (codePoint < 0x20) return false;
  if (codePoint >= 0x7f && codePoint <= 0x9f) return false;
  if (codePoint >= 0xd800 && codePoint <= 0xdfff) return false;
  if (codePoint >= 0xe000 && codePoint <= 0xf8ff) return false; // BMP PUA (e.g. Symbol U+F02A)
  if (codePoint >= 0xf0000) return false; // Supplementary PUA
  return true;
}

/**
 * Exact Symbol/Wingdings Private Use Area -> Unicode twin map matching `@stll/folio-core`
 * (`utils/ooxmlSymbol.ts`), used to format human-readable refusal and warning quotes for `<w:sym>`.
 */
const FOLIO_SYMBOL_DISPLAY_TWINS: Readonly<Record<string, Readonly<Record<number, string>>>> = {
  symbol: {
    0xf0b7: '•',
  },
  wingdings: {
    0xf06e: '■',
    0xf06f: '○',
    0xf0a7: '■',
    0xf0fc: '✓',
  },
};

function resolveFolioSymbolDisplay(font: string, codePoint: number): { mappedCh?: string; quoteText: string } {
  const mappedCh = FOLIO_SYMBOL_DISPLAY_TWINS[font.trim().toLowerCase()]?.[codePoint];
  if (mappedCh) return { mappedCh, quoteText: mappedCh };
  if (isPrintableNonPua(codePoint)) return { quoteText: String.fromCodePoint(codePoint) };
  return { quoteText: '[symbol]' };
}

function formatMissingSpecQuote(spec: DocxParagraphSpec): string {
  const raw = spec.rawText || spec.segments.join(' ');
  const collapsed = raw.replace(/\s+/g, ' ').trim();
  if (collapsed.length > 0) {
    // Collapse repeated consecutive "[symbol]" placeholders (e.g. multi-char unknown PUA sym-only para)
    const cleaned = collapsed.replace(/(?:\[symbol\]\s*){2,}/g, '[symbol]').trim();
    return shortenQuote(cleaned);
  }
  if (spec.purelyDynamic) {
    const dyn = spec.atoms.find((a): a is Extract<ParagraphAtom, { kind: 'dynamic' }> => a.kind === 'dynamic');
    return dyn?.fieldName ? `[pole ${dyn.fieldName}]` : '[pole]';
  }
  return '[symbol]';
}

export function formatUnencodableChar(codePoint: number): string {
  const hex = formatCodePointHex(codePoint);
  if (isPrintableNonPua(codePoint)) {
    return `„${String.fromCodePoint(codePoint)}” (${hex})`;
  }
  return hex;
}

const UNSUPPORTED_CONSTRUCT_LABELS_PL: Record<string, string> = {
  textEffect: 'animowane efekty tekstu',
  horizontalScale: 'poziome skalowanie znaków',
  emphasisMark: 'znaki wyróżnienia nad tekstem',
  textShadowEffect: 'efekty cienia lub wytłoczenia tekstu',
  mathRun: 'wzory matematyczne',
  imageFormat: 'obrazy w nieobsługiwanym formacie',
  imageSource: 'obrazy zewnętrzne lub niedostępne',
  unresolvedColor: 'niestandardowe kolory',
  bidiReordering: 'tekst dwukierunkowy',
  verticalCellText: 'pionowy kierunek tekstu w tabeli',
  pageBorders: 'obramowanie strony',
  watermark: 'znak wodny',
  footnoteContent: 'część treści przypisów dolnych',
  headerFooterContent: 'część treści nagłówka lub stopki',
  textBoxVerticalAlign: 'pionowe wyrównanie w polu tekstowym',
  textBoxGradientFill: 'wypełnienie gradientowe pola tekstowego',
  fragmentKind: 'nieobsługiwany fragment układu',
  missingBlock: 'brakujący blok układu',
  measureMismatch: 'niezgodność pomiaru układu',
};

const GENERIC_UNSUPPORTED_LABEL_PL = 'inne nieobsługiwane elementy dokumentu';

export function translateUnsupportedConstruct(construct: string): string {
  return UNSUPPORTED_CONSTRUCT_LABELS_PL[construct] ?? GENERIC_UNSUPPORTED_LABEL_PL;
}

export function pdfWarningsFingerprint(input: {
  unencodable: ReadonlyArray<{ codePoint: number }>;
  unsupported: ReadonlyArray<{ construct: string; pageIndex: number; detail: string }>;
  overlapPages: readonly number[];
  hasHeaderOverlap: boolean;
  hasFooterOverlap: boolean;
  missingFonts?: readonly PdfMissingFont[];
  warnings: readonly string[];
}): string {
  const missingFonts = (input.missingFonts ?? [])
    .map((f) => `${f.requested}|${f.altName ?? ''}|${f.substitutedWith}`)
    .sort();
  const canonical = JSON.stringify({
    codePoints: [...new Set(input.unencodable.map((u) => u.codePoint))].sort((a, b) => a - b),
    unsupported: [...input.unsupported]
      .map((u) => `${u.construct}@${u.pageIndex}:${u.detail}`)
      .sort(),
    overlapPages: [...input.overlapPages].sort((a, b) => a - b),
    hasHeaderOverlap: input.hasHeaderOverlap,
    hasFooterOverlap: input.hasFooterOverlap,
    ...(missingFonts.length > 0 ? { missingFonts } : {}),
    warnings: [...input.warnings],
  });
  return crypto.createHash('sha256').update(canonical).digest('hex');
}

// ---------------------------------------------------------------------------
// OOXML story, styles, & paragraph extraction
// ---------------------------------------------------------------------------

const DYNAMIC_FIELD_RE = /^\s*(PAGE|NUMPAGES|SECTIONPAGES|DATE|TIME|SAVEDATE|CREATEDATE|PRINTDATE|PAGEREF|SEQ)\b/i;
const NUMERIC_DYNAMIC_FIELD_RE = /^\s*(?:PAGE|NUMPAGES|SECTIONPAGES|PAGEREF|SEQ)\b/i;
/** Case-sensitive OOXML `\* roman` switch for lowercase Roman numerals (`\* ROMAN` is uppercase). */
const LOWER_ROMAN_SWITCH_RE = /\\\*\s*roman\b/;
/** Format switches that render non-numeric strings for numeric fields (e.g. `\* ALPHABETIC`, `\* ArabicDash`). */
const NON_NUMERIC_SWITCH_RE = /\\\*\s*(?:ALPHABETIC|alphabetic|ArabicDash|CardText|OrdText|Ordinal|DollarText|Hex)\b/i;

function isDynamicFieldInstruction(instr: string): boolean {
  return DYNAMIC_FIELD_RE.test(instr.trim());
}

function isNumericDynamicFieldInstruction(instr: string): boolean {
  return NUMERIC_DYNAMIC_FIELD_RE.test(instr.trim());
}

function hasLowerRomanSwitch(instr: string): boolean {
  return LOWER_ROMAN_SWITCH_RE.test(instr);
}

function hasNonNumericSwitch(instr: string): boolean {
  return NON_NUMERIC_SWITCH_RE.test(instr);
}

function extractDynamicFieldName(instr: string): string | undefined {
  const m = DYNAMIC_FIELD_RE.exec(instr.trim());
  return m ? m[1].toUpperCase() : undefined;
}

function parseNumberedStyleIds(stylesXml: string): Set<string> {
  const info = new Map<string, { numId?: string; basedOn?: string }>();
  const parser = new SaxesParser({ xmlns: false });
  let curStyleId: string | null = null;
  let inPPr = false;
  let inNumPr = false;

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'style') {
      curStyleId = String(node.attributes['w:styleId'] ?? node.attributes.styleId ?? '') || null;
      if (curStyleId && !info.has(curStyleId)) info.set(curStyleId, {});
      return;
    }
    if (!curStyleId) return;
    const entry = info.get(curStyleId)!;
    if (local === 'basedOn') {
      entry.basedOn = String(node.attributes['w:val'] ?? node.attributes.val ?? '') || undefined;
    } else if (local === 'pPr') {
      inPPr = true;
    } else if (inPPr && local === 'numPr') {
      inNumPr = true;
    } else if (inNumPr && local === 'numId') {
      entry.numId = String(node.attributes['w:val'] ?? node.attributes.val ?? '');
    }
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'style') {
      curStyleId = null;
      inPPr = false;
      inNumPr = false;
    } else if (local === 'pPr') {
      inPPr = false;
      inNumPr = false;
    } else if (local === 'numPr') {
      inNumPr = false;
    }
  });

  parser.write(stylesXml).close();

  const numbered = new Set<string>();
  const resolveNum = (id: string, seen = new Set<string>()): boolean => {
    if (seen.has(id)) return false;
    seen.add(id);
    const e = info.get(id);
    if (!e) return false;
    if (e.numId !== undefined) return e.numId !== '' && e.numId !== '0';
    if (e.basedOn) return resolveNum(e.basedOn, seen);
    return false;
  };
  for (const id of info.keys()) {
    if (resolveNum(id)) numbered.add(id);
  }
  return numbered;
}

function parseRelsMap(relsXml: string): Map<string, string> {
  const map = new Map<string, string>();
  const parser = new SaxesParser({ xmlns: false });
  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'Relationship') {
      const id = String(node.attributes.Id ?? '');
      const target = String(node.attributes.Target ?? '');
      if (id && target) {
        const normalized = target.startsWith('/') ? target.slice(1) : `word/${target.replace(/^\.\//, '')}`;
        map.set(id, normalized);
      }
    }
  });
  parser.write(relsXml).close();
  return map;
}

interface ActiveHfRef {
  part: string;
  types: Array<'default' | 'first' | 'even'>;
}

function parseActiveHeaderFooterParts(
  docXml: string,
  relsMap: Map<string, string>,
  evenAndOddHeaders: boolean,
): {
  headerRefs: ActiveHfRef[];
  footerRefs: ActiveHfRef[];
  hasTitlePg: boolean;
  sections: SectionInfo[];
  sectionCount: number;
  topMarginPt: number;
  bottomMarginPt: number;
} {
  const headerTypesByPart = new Map<string, Set<'default' | 'first' | 'even'>>();
  const footerTypesByPart = new Map<string, Set<'default' | 'first' | 'even'>>();
  const sections: SectionInfo[] = [];
  let anyTitlePg = false;
  let maxTopMarginPt = 0;
  let maxBottomMarginPt = 0;

  const DEFAULT_MARGIN_PT = 72; // OOXML default 1440 twips = 1 inch = 72 pt
  const parser = new SaxesParser({ xmlns: false });
  let skipDepth = 0;
  let inSectPr = false;
  let sectTitlePg = false;
  let sectTopMarginPt = DEFAULT_MARGIN_PT;
  let sectBottomMarginPt = DEFAULT_MARGIN_PT;
  let sectPgNumStart: number | undefined;
  let sectHeaders: Array<{ type: 'default' | 'first' | 'even'; rId: string }> = [];
  let sectFooters: Array<{ type: 'default' | 'first' | 'even'; rId: string }> = [];

  const normType = (raw: string): 'default' | 'first' | 'even' =>
    raw === 'first' ? 'first' : raw === 'even' ? 'even' : 'default';

  const flushSection = () => {
    const prev = sections.at(-1);
    const headersByType: Partial<Record<'default' | 'first' | 'even', string>> = prev ? { ...prev.headersByType } : {};
    const footersByType: Partial<Record<'default' | 'first' | 'even', string>> = prev ? { ...prev.footersByType } : {};

    if (sectTitlePg) anyTitlePg = true;
    if (sectTopMarginPt > maxTopMarginPt) maxTopMarginPt = sectTopMarginPt;
    if (sectBottomMarginPt > maxBottomMarginPt) maxBottomMarginPt = sectBottomMarginPt;

    for (const h of sectHeaders) {
      const target = relsMap.get(h.rId);
      if (target) headersByType[h.type] = target;
    }
    for (const f of sectFooters) {
      const target = relsMap.get(f.rId);
      if (target) footersByType[f.type] = target;
    }

    const allowed: Array<'default' | 'first' | 'even'> = ['default'];
    if (sectTitlePg) allowed.push('first');
    if (evenAndOddHeaders) allowed.push('even');

    for (const t of allowed) {
      const hPart = headersByType[t];
      if (hPart) {
        let set = headerTypesByPart.get(hPart);
        if (!set) {
          set = new Set();
          headerTypesByPart.set(hPart, set);
        }
        set.add(t);
      }
      const fPart = footersByType[t];
      if (fPart) {
        let set = footerTypesByPart.get(fPart);
        if (!set) {
          set = new Set();
          footerTypesByPart.set(fPart, set);
        }
        set.add(t);
      }
    }

    sections.push({
      sectionIndex: sections.length,
      titlePg: sectTitlePg,
      topMarginPt: sectTopMarginPt,
      bottomMarginPt: sectBottomMarginPt,
      ...(sectPgNumStart !== undefined ? { pgNumStart: sectPgNumStart } : {}),
      headersByType,
      footersByType,
    });
  };

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (skipDepth > 0) {
      skipDepth += 1;
      return;
    }
    if (local === 'Fallback' || local === 'del' || local === 'moveFrom') {
      skipDepth = 1;
      return;
    }
    if (local === 'sectPr') {
      inSectPr = true;
      sectTitlePg = false;
      sectTopMarginPt = DEFAULT_MARGIN_PT;
      sectBottomMarginPt = DEFAULT_MARGIN_PT;
      sectPgNumStart = undefined;
      sectHeaders = [];
      sectFooters = [];
      return;
    }
    if (!inSectPr) return;
    if (local === 'titlePg') {
      const val = String(node.attributes['w:val'] ?? node.attributes.val ?? '1').toLowerCase();
      if (val !== '0' && val !== 'false') sectTitlePg = true;
    } else if (local === 'pgMar') {
      const topRaw = Number(node.attributes['w:top'] ?? node.attributes.top);
      const bottomRaw = Number(node.attributes['w:bottom'] ?? node.attributes.bottom);
      if (Number.isFinite(topRaw)) sectTopMarginPt = Math.abs(topRaw) / 20;
      if (Number.isFinite(bottomRaw)) sectBottomMarginPt = Math.abs(bottomRaw) / 20;
    } else if (local === 'pgNumType') {
      const startAttr = node.attributes['w:start'] ?? node.attributes.start;
      if (startAttr !== undefined && String(startAttr).trim() !== '') {
        const startRaw = Number(startAttr);
        if (Number.isInteger(startRaw) && startRaw >= 0) sectPgNumStart = startRaw;
      }
    } else if (local === 'headerReference') {
      const type = normType(String(node.attributes['w:type'] ?? node.attributes.type ?? 'default'));
      const rId = String(node.attributes['r:id'] ?? node.attributes.id ?? '');
      if (rId) sectHeaders.push({ type, rId });
    } else if (local === 'footerReference') {
      const type = normType(String(node.attributes['w:type'] ?? node.attributes.type ?? 'default'));
      const rId = String(node.attributes['r:id'] ?? node.attributes.id ?? '');
      if (rId) sectFooters.push({ type, rId });
    }
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop();
    if (skipDepth > 0) {
      skipDepth -= 1;
      return;
    }
    if (local === 'sectPr' && inSectPr) {
      flushSection();
      inSectPr = false;
    }
  });

  parser.write(docXml).close();

  const headerRefs: ActiveHfRef[] = [...headerTypesByPart.entries()]
    .map(([part, set]) => ({ part, types: [...set] }))
    .sort((a, b) => a.part.localeCompare(b.part));
  const footerRefs: ActiveHfRef[] = [...footerTypesByPart.entries()]
    .map(([part, set]) => ({ part, types: [...set] }))
    .sort((a, b) => a.part.localeCompare(b.part));

  return {
    headerRefs,
    footerRefs,
    hasTitlePg: anyTitlePg,
    sections,
    sectionCount: Math.max(sections.length, 1),
    topMarginPt: sections.length > 0 ? maxTopMarginPt : DEFAULT_MARGIN_PT,
    bottomMarginPt: sections.length > 0 ? maxBottomMarginPt : DEFAULT_MARGIN_PT,
  };
}

function parseReferencedNoteIds(docXml: string): { footnoteIds: string[]; endnoteIds: string[] } {
  const footnoteIds: string[] = [];
  const endnoteIds: string[] = [];
  const fnSeen = new Set<string>();
  const enSeen = new Set<string>();
  const parser = new SaxesParser({ xmlns: false });
  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'footnoteReference') {
      const id = String(node.attributes['w:id'] ?? node.attributes.id ?? '');
      if (id && !fnSeen.has(id)) {
        fnSeen.add(id);
        footnoteIds.push(id);
      }
    } else if (local === 'endnoteReference') {
      const id = String(node.attributes['w:id'] ?? node.attributes.id ?? '');
      if (id && !enSeen.has(id)) {
        enSeen.add(id);
        endnoteIds.push(id);
      }
    }
  });
  parser.write(docXml).close();
  return { footnoteIds, endnoteIds };
}

// Pin Folio's existing headless defaults for both rendering and verification.
const PDF_FIELD_CLOCK = { locale: 'en-US', timeZone: 'UTC' } as const;
const LIVE_EVALUATED_DYNAMIC_FIELDS = new Set(['PAGE', 'NUMPAGES']);

interface FieldFrame {
  phase: 'instr' | 'result';
  instr: string;
  dynamic: boolean;
  cachedText: string;
  atomRef?: Extract<ParagraphAtom, { kind: 'dynamic' }>;
}

interface ParagraphAcc {
  rawParts: string[];
  atoms: ParagraphAtom[];
  currentText: string;
  hasDynamicField: boolean;
  hasDrawing: boolean;
  endsSection: boolean;
  pStyle?: string;
  directNumId?: string;
  hasNumPr: boolean;
  inTableHeader: boolean;
}

function extractParagraphsFromXml(
  xml: string,
  story: StoryKind,
  partName: string,
  numberedStyleIds: ReadonlySet<string>,
  options: {
    clock?: Readonly<Record<"DATE" | "TIME", string>>;
    allowedNoteIdsOrder?: readonly string[];
    hfType?: 'default' | 'first' | 'even';
    hfTypes?: ReadonlyArray<'default' | 'first' | 'even'>;
  } = {},
): DocxParagraphSpec[] {
  const allowedNoteSet = options.allowedNoteIdsOrder ? new Set(options.allowedNoteIdsOrder) : null;
  const resultsByNoteId = new Map<string, DocxParagraphSpec[]>();
  const results: DocxParagraphSpec[] = [];
  let leadingEmptyParas = 0;
  let trailingEmptyParas = 0;
  let seenNonEmptyPara = false;
  let currentSectionIdx = 0;
  const parser = new SaxesParser({ xmlns: false });

  let skipDepth = 0;
  let currentNoteId: string | null = null;
  const trHeaderStack: boolean[] = [];
  let inTrPr = false;
  const paraStack: ParagraphAcc[] = [];
  let inPPr = false;
  let inNumPr = false;
  let inRun = false;
  let inRPr = false;
  let runHidden = false;
  let inText = false;
  let inInstrText = false;
  const fieldStack: FieldFrame[] = [];

  const flushTextAtom = (acc: ParagraphAcc) => {
    const norm = normalizeForPdfMatch(acc.currentText);
    if (norm.length > 0) {
      const prev = acc.atoms.at(-1);
      if (prev && prev.kind === 'text') prev.value += norm;
      else acc.atoms.push({ kind: 'text', value: norm });
    }
    acc.currentText = '';
  };

  const pushMarker = (
    acc: ParagraphAcc,
    kind: 'dynamic' | 'noteRef',
    dynInfo?: {
      numeric?: boolean;
      allowLowerRoman?: boolean;
      hasNonNumericSwitch?: boolean;
      alwaysRendered?: boolean;
      fieldName?: string;
      instruction?: string;
    },
  ): Extract<ParagraphAtom, { kind: 'dynamic' }> | undefined => {
    flushTextAtom(acc);
    if (kind === 'dynamic') {
      const prev = acc.atoms.at(-1);
      const instruction = dynInfo?.instruction?.trim().toUpperCase();
      const clockText = instruction === 'DATE' || instruction === 'TIME' ? options.clock?.[instruction] : undefined;
      let ref: Extract<ParagraphAtom, { kind: 'dynamic' }>;
      if (!prev || prev.kind !== 'dynamic') {
        ref = {
          kind: 'dynamic',
          ...(dynInfo?.numeric ? { numeric: true } : {}),
          ...(dynInfo?.allowLowerRoman ? { allowLowerRoman: true } : {}),
          ...(dynInfo?.hasNonNumericSwitch ? { hasNonNumericSwitch: true } : {}),
          ...(dynInfo?.alwaysRendered ? { alwaysRendered: true } : {}),
          ...(dynInfo?.fieldName ? { fieldName: dynInfo.fieldName } : {}),
          ...(clockText ? { liveClockText: clockText } : {}),
        };
        acc.atoms.push(ref);
      } else {
        ref = prev;
        // Adjacent fields share one atom. Only accept a live value covering every field.
        prev.liveClockText = prev.liveClockText && clockText ? prev.liveClockText + clockText : undefined;
        if (!dynInfo?.numeric) prev.numeric = false;
        if (dynInfo?.allowLowerRoman) prev.allowLowerRoman = true;
        if (dynInfo?.hasNonNumericSwitch) prev.hasNonNumericSwitch = true;
        if (dynInfo?.alwaysRendered) prev.alwaysRendered = true;
      }
      acc.hasDynamicField = true;
      acc.rawParts.push(' ');
      return ref;
    } else if (acc.atoms.at(-1)?.kind !== 'noteRef') {
      acc.atoms.push({ kind: 'noteRef' });
    }
    return undefined;
  };

  const commitDynamicFieldFrame = (frame: FieldFrame | undefined) => {
    if (frame?.dynamic && frame.atomRef) {
      const norm = normalizeForPdfMatch(frame.cachedText);
      if (norm.length > 0) {
        frame.atomRef.cachedText = (frame.atomRef.cachedText ?? '') + norm;
      }
    }
  };

  const inDynamicFieldResult = (): boolean => fieldStack.some((f) => f.phase === 'result' && f.dynamic);
  const inFieldInstr = (): boolean => fieldStack.some((f) => f.phase === 'instr');

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop() ?? node.name;

    if (skipDepth > 0) {
      skipDepth += 1;
      return;
    }

    if (local === 'Fallback' || local === 'del' || local === 'moveFrom') {
      skipDepth = 1;
      return;
    }

    if (local === 'tr') {
      trHeaderStack.push(false);
      return;
    }
    if (local === 'trPr') {
      inTrPr = true;
      return;
    }
    if (inTrPr && local === 'tblHeader') {
      const val = String(node.attributes['w:val'] ?? node.attributes.val ?? '1').toLowerCase();
      if (val !== '0' && val !== 'false' && trHeaderStack.length > 0) {
        trHeaderStack[trHeaderStack.length - 1] = true;
      }
      return;
    }

    if (local === 'footnote' || local === 'endnote') {
      const noteType = String(node.attributes['w:type'] ?? node.attributes.type ?? '');
      const noteId = String(node.attributes['w:id'] ?? node.attributes.id ?? '');
      if (
        noteType === 'separator' ||
        noteType === 'continuationSeparator' ||
        noteType === 'continuationNotice' ||
        noteId === '-1' ||
        noteId === '0' ||
        (allowedNoteSet && allowedNoteSet.size > 0 && !allowedNoteSet.has(noteId))
      ) {
        skipDepth = 1;
        return;
      }
      currentNoteId = noteId;
      return;
    }

    if (local === 'p') {
      paraStack.push({
        rawParts: [],
        atoms: [],
        currentText: '',
        hasDynamicField: false,
        hasDrawing: false,
        endsSection: false,
        hasNumPr: false,
        inTableHeader: trHeaderStack.some(Boolean),
      });
      return;
    }

    const curPara = paraStack.at(-1);
    if (!curPara) return;

    if (local === 'drawing' || local === 'pict' || local === 'object') {
      curPara.hasDrawing = true;
      return;
    }

    if (local === 'pPr' && !inRun) {
      inPPr = true;
      return;
    }
    if (inPPr && local === 'sectPr') {
      curPara.endsSection = true;
      return;
    }
    if (inPPr && local === 'pStyle') {
      curPara.pStyle = String(node.attributes['w:val'] ?? node.attributes.val ?? '') || undefined;
      return;
    }
    if (inPPr && local === 'numPr') {
      inNumPr = true;
      curPara.hasNumPr = true;
      return;
    }
    if (inNumPr && local === 'numId') {
      curPara.directNumId = String(node.attributes['w:val'] ?? node.attributes.val ?? '');
      return;
    }

    if (local === 'fldSimple') {
      const instr = String(node.attributes['w:instr'] ?? node.attributes.instr ?? '');
      const insideOuterInstr = inFieldInstr();
      const dynamic = !insideOuterInstr && isDynamicFieldInstruction(instr);
      const fieldName = dynamic ? extractDynamicFieldName(instr) : undefined;
      const atomRef = dynamic
        ? pushMarker(curPara, 'dynamic', {
            instruction: instr,
            numeric: isNumericDynamicFieldInstruction(instr),
            allowLowerRoman: hasLowerRomanSwitch(instr),
            hasNonNumericSwitch: hasNonNumericSwitch(instr),
            alwaysRendered: fieldName !== undefined && LIVE_EVALUATED_DYNAMIC_FIELDS.has(fieldName),
            fieldName,
          })
        : undefined;
      fieldStack.push({ phase: 'result', instr, dynamic, cachedText: '', atomRef });
      return;
    }

    if (local === 'r') {
      inRun = true;
      inRPr = false;
      runHidden = false;
      return;
    }

    if (inRun && local === 'rPr') {
      inRPr = true;
      return;
    }

    if (inRPr && (local === 'vanish' || local === 'specVanish' || local === 'webHidden')) {
      const val = String(node.attributes['w:val'] ?? node.attributes.val ?? '1').toLowerCase();
      if (val !== '0' && val !== 'false') runHidden = true;
      return;
    }

    if (local === 'fldChar') {
      const charType = String(node.attributes['w:fldCharType'] ?? node.attributes.fldCharType ?? '');
      if (charType === 'begin') {
        fieldStack.push({ phase: 'instr', instr: '', dynamic: false, cachedText: '' });
      } else if (charType === 'separate') {
        const top = fieldStack.at(-1);
        if (top) {
          // A field nested inside an outer field's instruction (e.g. `{ IF { PAGE } = 1 "..." "..." }`)
          // is an instruction operand, not visible paragraph output — do not emit a dynamic atom for it.
          const insideOuterInstr = fieldStack.slice(0, -1).some((f) => f.phase === 'instr');
          top.phase = 'result';
          top.dynamic = !insideOuterInstr && isDynamicFieldInstruction(top.instr);
          if (top.dynamic) {
            const fieldName = extractDynamicFieldName(top.instr);
            top.atomRef = pushMarker(curPara, 'dynamic', {
              instruction: top.instr,
              numeric: isNumericDynamicFieldInstruction(top.instr),
              allowLowerRoman: hasLowerRomanSwitch(top.instr),
              hasNonNumericSwitch: hasNonNumericSwitch(top.instr),
              alwaysRendered: fieldName !== undefined && LIVE_EVALUATED_DYNAMIC_FIELDS.has(fieldName),
              fieldName,
            });
          }
        }
      } else if (charType === 'end') {
        commitDynamicFieldFrame(fieldStack.pop());
      }
      return;
    }

    if (local === 'instrText') {
      inInstrText = true;
      return;
    }

    if (local === 'pgNum') {
      if (!inFieldInstr()) {
        pushMarker(curPara, 'dynamic', { numeric: true, alwaysRendered: true, fieldName: 'PAGE' });
      }
      return;
    }

    if (local === 'footnoteReference' || local === 'endnoteReference') {
      pushMarker(curPara, 'noteRef');
      return;
    }

    if (local === 't' && !runHidden) {
      inText = true;
      return;
    }

    if (!runHidden && (local === 'tab' || local === 'br' || local === 'cr')) {
      curPara.rawParts.push(' ');
      return;
    }

    if (!runHidden && local === 'noBreakHyphen' && !inDynamicFieldResult() && !inFieldInstr()) {
      curPara.rawParts.push('-');
      curPara.currentText += '-';
      return;
    }

    if (!runHidden && local === 'sym' && !inDynamicFieldResult() && !inFieldInstr()) {
      const hex = String(node.attributes['w:char'] ?? node.attributes.char ?? '');
      const font = String(node.attributes['w:font'] ?? node.attributes.font ?? '');
      const cp = parseInt(hex, 16);
      if (!Number.isNaN(cp) && cp > 0) {
        const ch = String.fromCodePoint(cp);
        const { mappedCh, quoteText } = resolveFolioSymbolDisplay(font, cp);
        curPara.rawParts.push(quoteText);
        flushTextAtom(curPara);
        curPara.atoms.push({ kind: 'sym', ch, ...(mappedCh ? { mappedCh } : {}) });
      }
    }
  });

  parser.on('text', (text) => {
    if (skipDepth > 0) return;
    if (inInstrText) {
      const top = fieldStack.at(-1);
      if (top) top.instr += text;
      return;
    }
    if (!inText || runHidden) return;
    const curPara = paraStack.at(-1);
    if (!curPara) return;
    if (inFieldInstr()) return;
    if (inDynamicFieldResult()) {
      for (let k = fieldStack.length - 1; k >= 0; k -= 1) {
        const frame = fieldStack[k];
        if (frame.phase === 'result' && frame.dynamic) {
          frame.cachedText += text;
          break;
        }
      }
      return;
    }
    curPara.rawParts.push(text);
    curPara.currentText += text;
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop() ?? node.name;

    if (skipDepth > 0) {
      skipDepth -= 1;
      return;
    }

    if (local === 'trPr') inTrPr = false;
    else if (local === 'tr') trHeaderStack.pop();
    else if (local === 'footnote' || local === 'endnote') currentNoteId = null;
    else if (local === 'pPr' && !inRun) {
      inPPr = false;
      inNumPr = false;
    } else if (local === 'numPr') inNumPr = false;
    else if (local === 't') inText = false;
    else if (local === 'instrText') inInstrText = false;
    else if (local === 'rPr') inRPr = false;
    else if (local === 'r') {
      inRun = false;
      inRPr = false;
      runHidden = false;
    } else if (local === 'fldSimple') {
      commitDynamicFieldFrame(fieldStack.pop());
    } else if (local === 'p') {
      const acc = paraStack.pop();
      if (!acc) return;
      flushTextAtom(acc);
      const segments = acc.atoms.filter((a): a is { kind: 'text'; value: string } => a.kind === 'text').map((a) => a.value);
      const rawText = acc.rawParts.join('').replace(/\s+/g, ' ').trim();
      const hasAutoNumbering =
        acc.directNumId !== undefined
          ? acc.directNumId !== '' && acc.directNumId !== '0'
          : acc.hasNumPr || (acc.pStyle !== undefined && numberedStyleIds.has(acc.pStyle));

      const hasStaticAtom = acc.atoms.some((a) => a.kind === 'text' || a.kind === 'sym');
      if (hasStaticAtom || acc.hasDynamicField) {
        seenNonEmptyPara = true;
        trailingEmptyParas = 0;
        const spec: DocxParagraphSpec = {
          story,
          partName,
          ...(options.hfType ? { hfType: options.hfType } : {}),
          ...(options.hfTypes ? { hfTypes: options.hfTypes } : {}),
          ...(story === 'body' ? { sectionIndex: currentSectionIdx } : {}),
          rawText,
          atoms: acc.atoms,
          segments,
          hasDynamicField: acc.hasDynamicField,
          purelyDynamic: !hasStaticAtom && acc.hasDynamicField,
          hasAutoNumbering,
          ...(acc.inTableHeader ? { inTableHeader: true } : {}),
        };
        if (currentNoteId !== null && options.allowedNoteIdsOrder) {
          const list = resultsByNoteId.get(currentNoteId) ?? [];
          list.push(spec);
          resultsByNoteId.set(currentNoteId, list);
        } else {
          results.push(spec);
        }
      } else if (paraStack.length === 0 && !acc.hasDrawing) {
        if (!seenNonEmptyPara) leadingEmptyParas += 1;
        else trailingEmptyParas += 1;
      }
      if (paraStack.length === 0 && acc.endsSection) {
        currentSectionIdx += 1;
      }
    }
  });

  parser.write(xml).close();

  if (story === 'header' && leadingEmptyParas > 0) {
    for (const s of results) s.hfLeadingEmpty = leadingEmptyParas;
  }
  if (story === 'footer' && trailingEmptyParas > 0) {
    for (const s of results) s.hfTrailingEmpty = trailingEmptyParas;
  }

  if (options.allowedNoteIdsOrder) {
    // Emit notes in document reference order (the order they appear in the PDF)
    const ordered: DocxParagraphSpec[] = [];
    for (const id of options.allowedNoteIdsOrder) {
      const list = resultsByNoteId.get(id);
      if (list) ordered.push(...list);
    }
    return ordered;
  }

  return results;
}

export async function extractDocxStories(docxBytes: Uint8Array, timestamp?: string): Promise<DocxStories> {
  // Folio evaluates unformatted DATE and TIME at the export instant, independently
  // of the host locale. Keep cached results as a second exact possibility.
  const instant = timestamp ? new Date(timestamp) : undefined;
  const clock = instant && Number.isFinite(instant.getTime()) ? {
    DATE: normalizeForPdfMatch(instant.toLocaleDateString(PDF_FIELD_CLOCK.locale, PDF_FIELD_CLOCK)),
    TIME: normalizeForPdfMatch(instant.toLocaleTimeString(PDF_FIELD_CLOCK.locale, PDF_FIELD_CLOCK)),
  } : undefined;
  const zip = await JSZip.loadAsync(docxBytes);
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    return {
      body: [],
      footnotes: [],
      endnotes: [],
      headers: [],
      footers: [],
      tableHeaders: [],
      hasTitlePg: false,
      hasEvenAndOddHeaders: false,
      sections: [],
      sectionCount: 1,
      topMarginPt: 72,
      bottomMarginPt: 72,
    };
  }
  const docXml = await docFile.async('string');
  const stylesFile = zip.file('word/styles.xml');
  const numberedStyleIds = stylesFile ? parseNumberedStyleIds(await stylesFile.async('string')) : new Set<string>();
  const relsFile = zip.file('word/_rels/document.xml.rels');
  const relsMap = relsFile ? parseRelsMap(await relsFile.async('string')) : new Map<string, string>();
  const settingsFile = zip.file('word/settings.xml');
  const settingsXml = settingsFile ? await settingsFile.async('string') : '';
  const hasEvenAndOddHeaders =
    /<w:evenAndOddHeaders(?:\s[^>]*)?(?:\/?>)/i.test(settingsXml) &&
    !/<w:evenAndOddHeaders[^>]*w:val="(?:0|false)"/i.test(settingsXml);

  const { headerRefs, footerRefs, hasTitlePg, sections, sectionCount, topMarginPt, bottomMarginPt } =
    parseActiveHeaderFooterParts(docXml, relsMap, hasEvenAndOddHeaders);
  const { footnoteIds, endnoteIds } = parseReferencedNoteIds(docXml);

  const body = extractParagraphsFromXml(docXml, 'body', 'word/document.xml', numberedStyleIds, { clock });
  const tableHeaders = body.filter((p) => p.inTableHeader);

  const fnFile = zip.file('word/footnotes.xml');
  const footnotes =
    fnFile && footnoteIds.length > 0
      ? extractParagraphsFromXml(await fnFile.async('string'), 'footnote', 'word/footnotes.xml', numberedStyleIds, {
          clock,
          allowedNoteIdsOrder: footnoteIds,
        })
      : [];

  const enFile = zip.file('word/endnotes.xml');
  const endnotes =
    enFile && endnoteIds.length > 0
      ? extractParagraphsFromXml(await enFile.async('string'), 'endnote', 'word/endnotes.xml', numberedStyleIds, {
          clock,
          allowedNoteIdsOrder: endnoteIds,
        })
      : [];

  const headers: DocxParagraphSpec[] = [];
  for (const ref of headerRefs) {
    const f = zip.file(ref.part);
    if (!f) continue;
    headers.push(
      ...extractParagraphsFromXml(await f.async('string'), 'header', ref.part, numberedStyleIds, {
        clock,
        hfType: ref.types[0],
        hfTypes: ref.types,
      }),
    );
  }

  const footers: DocxParagraphSpec[] = [];
  for (const ref of footerRefs) {
    const f = zip.file(ref.part);
    if (!f) continue;
    footers.push(
      ...extractParagraphsFromXml(await f.async('string'), 'footer', ref.part, numberedStyleIds, {
        clock,
        hfType: ref.types[0],
        hfTypes: ref.types,
      }),
    );
  }

  return {
    body,
    footnotes,
    endnotes,
    headers,
    footers,
    tableHeaders,
    hasTitlePg,
    hasEvenAndOddHeaders,
    sections,
    sectionCount,
    topMarginPt,
    bottomMarginPt,
  };
}

// ---------------------------------------------------------------------------
// Atomic PDF visual line segments
// ---------------------------------------------------------------------------

/**
 * Groups consecutive visible, non-rotated PDF text boxes on the same baseline with tight horizontal
 * continuity into atomic line segments. Horizontal gaps (table column boundaries, tabs, list label
 * tabs) start a new segment so separate table cells on the same row are never fused into one string.
 */
export function buildPdfLineSegments(pages: readonly ExtractedPdfPage[]): PdfLineSegment[][] {
  let nextId = 0;
  return pages.map((page) => {
    const segments: PdfLineSegment[] = [];
    for (const item of page.items) {
      if (item.rotated) continue;
      const itemNorm = normalizeForPdfMatch(item.text);
      if (itemNorm.length === 0) continue;

      const prev = segments.at(-1);
      const itemMidY = (item.y1 + item.y2) / 2;
      const prevMidY = prev ? (prev.y1 + prev.y2) / 2 : Number.NaN;
      const maxFs = prev ? Math.max(item.fontSizePt, prev.fontSizePt) : item.fontSizePt;
      const tolY = Math.max(2.0, 0.35 * maxFs);
      const gapX = prev ? item.x1 - prev.x2 : Number.POSITIVE_INFINITY;
      const tightHorizontal = prev !== undefined && gapX >= -Math.max(2.0, 0.4 * maxFs) && gapX <= Math.max(3.5, 0.55 * maxFs);

      if (prev && tightHorizontal && Math.abs(itemMidY - prevMidY) <= tolY) {
        prev.text += item.text;
        prev.normText += itemNorm;
        prev.x1 = Math.min(prev.x1, item.x1);
        prev.y1 = Math.min(prev.y1, item.y1);
        prev.x2 = Math.max(prev.x2, item.x2);
        prev.y2 = Math.max(prev.y2, item.y2);
        prev.fontSizePt = Math.max(prev.fontSizePt, item.fontSizePt);
        prev.items.push(item);
      } else {
        segments.push({
          id: nextId++,
          pageNumber: page.pageNumber,
          text: item.text,
          normText: itemNorm,
          x1: item.x1,
          y1: item.y1,
          x2: item.x2,
          y2: item.y2,
          fontSizePt: item.fontSizePt,
          role: 'unassigned',
          items: [item],
        });
      }
    }
    return segments;
  });
}

// ---------------------------------------------------------------------------
// Whole-paragraph anchored matching (R6c-B Guard 1 + Should-fix #3)
// ---------------------------------------------------------------------------

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Leading automatic numbering / bullet / note marker pattern, ONLY enabled when the OOXML paragraph
 * actually carries automatic numbering (`<w:numPr>` direct or via style) or is a footnote/endnote.
 */
const AUTO_NUMBERING_PREFIX_PATTERN =
  '(?:(?:§|Art\\.)?\\d+(?:\\.\\d+)*[.)]?|[a-zA-Z]{1,3}[.)]|[ivxlcdmIVXLCDM]{1,6}[.)]?|[•●○■□▪▫–—\\-*†‡]|[0-9]{1,3}\\u25A1|\\uF02A)';

const LABEL_ONLY_REGEX = new RegExp(`^${AUTO_NUMBERING_PREFIX_PATTERN}$`, 'u');

/**
 * True when `prev` is a standalone automatic-numbering/note label segment sitting immediately
 * to the left of `curr` on the same visual line (e.g. hanging-indent "1." before "Przedmiot umowy.").
 */
function isSameLinePrecedingLabel(prev: PdfLineSegment, curr: PdfLineSegment): boolean {
  if (prev.pageNumber !== curr.pageNumber) return false;
  const maxFs = Math.max(prev.fontSizePt, curr.fontSizePt, 8);
  const yMidPrev = (prev.y1 + prev.y2) / 2;
  const yMidCurr = (curr.y1 + curr.y2) / 2;
  if (Math.abs(yMidPrev - yMidCurr) > Math.max(3, 0.45 * maxFs)) return false;
  const gapX = curr.x1 - prev.x2;
  if (gapX < -Math.max(2, 0.35 * maxFs) || gapX > 72) return false;
  return LABEL_ONLY_REGEX.test(prev.normText);
}

interface CompiledParagraphMatcher {
  spec: DocxParagraphSpec;
  allowLeadingLabel: boolean;
  /** True for field-only paragraphs (`purelyDynamic`) without long wrapping cached text: matches a single visual line segment. */
  singleSegmentOnly: boolean;
  /** True for purely-dynamic paragraphs whose OOXML cached result is empty (folio may emit nothing); consumes line if present, never reported missing. */
  optional: boolean;
  /** True when this matcher is a purely-dynamic numeric field (e.g. PAGE/NUMPAGES/SEQ without non-numeric switch/cached text). */
  isNumericDynamic: boolean;
  /** Normalized cached result text for purely-dynamic paragraphs (used for DP specificity tie-breaking). */
  cachedDynamicText?: string;
  /** Specificity score for optimal DP tie-breaking (exact literal chars > numeric fields > general fields > sym wildcards). */
  specificity: number;
  fullRegex: RegExp;
  bodyOnlyRegex: RegExp;
  /** Minimum possible length of the paragraph text (without numbering prefix). */
  minLen: number;
  /** Maximum plausible length of the paragraph text (with numbering prefix / dynamic fields / note refs). */
  maxLen: number;
  /** First literal static character prefix (up to first dynamic/noteRef/unencodable char) for fast pruning. */
  firstStaticChars: string;
  /** Exact static literal length for unencodable-only check. */
  onlyUnencodable: boolean;
}

const UPPER_NUMERIC_CACHED_RE = /^(?:\d{1,5}|[IVXLCDM]{1,6})$/;
const LOWER_NUMERIC_CACHED_RE = /^(?:\d{1,5}|[ivxlcdmIVXLCDM]{1,6})$/;

function compileParagraphMatcher(
  spec: DocxParagraphSpec,
  unencodableChars: ReadonlySet<string>,
): CompiledParagraphMatcher {
  const allowLeadingLabel = spec.hasAutoNumbering || spec.story === 'footnote' || spec.story === 'endnote';
  let singleSegmentOnly = spec.purelyDynamic;
  const optional =
    spec.purelyDynamic &&
    spec.atoms.every((a) => a.kind !== 'dynamic' || (!a.cachedText && !a.alwaysRendered));

  let bodyPattern = '';
  let minLen = 0;
  let maxLen = allowLeadingLabel ? 24 : 0;
  let firstStaticChars = '';
  let collectingPrefix = !allowLeadingLabel;
  let totalStaticChars = 0;
  let totalUnencodableStaticChars = 0;
  let exactLiteralChars = 0;
  let hasNumericDynamic = false;
  let hasGeneralDynamic = false;
  let cachedDynamicAcc = '';

  for (const atom of spec.atoms) {
    if (atom.kind === 'text') {
      for (const ch of atom.value) {
        totalStaticChars += 1;
        if (unencodableChars.has(ch)) {
          totalUnencodableStaticChars += 1;
          // Position-anchored wildcard: matches 1 substitute glyph at this exact position (never splits into fragments).
          bodyPattern += '[\\s\\S]';
          minLen += 1;
          maxLen += 1;
          collectingPrefix = false;
        } else {
          exactLiteralChars += 1;
          bodyPattern += escapeRegExp(ch);
          minLen += 1;
          maxLen += 1;
          if (collectingPrefix && firstStaticChars.length < 8) {
            firstStaticChars += ch;
          }
        }
      }
    } else if (atom.kind === 'sym') {
      // R6c-C (B1): folio maps Symbol/Wingdings Private Use Area code points (e.g. w:sym U+F0B7 -> "•" U+2022).
      // Treat each w:sym character as a position-anchored single-character wildcard.
      totalStaticChars += 1;
      if (unencodableChars.has(atom.ch) || (atom.mappedCh !== undefined && unencodableChars.has(atom.mappedCh))) {
        totalUnencodableStaticChars += 1;
      }
      bodyPattern += '[\\s\\S]';
      minLen += 1;
      maxLen += 1;
      collectingPrefix = false;
    } else if (atom.kind === 'noteRef') {
      // Only match footnote/endnote callout marks (digits, Roman numerals, or standard note symbols).
      bodyPattern += '(?:\\d{1,4}|[ivxlcdmIVXLCDM]{1,5}|[*†‡§])';
      minLen += 1;
      maxLen += 5;
      collectingPrefix = false;
    } else if (atom.kind === 'dynamic') {
      if (atom.cachedText) cachedDynamicAcc += atom.cachedText;
      const numericRe = atom.allowLowerRoman ? LOWER_NUMERIC_CACHED_RE : UPPER_NUMERIC_CACHED_RE;
      const cachedLooksNumeric = !atom.cachedText || numericRe.test(atom.cachedText);
      const useNumeric = Boolean(atom.numeric && !atom.hasNonNumericSwitch && cachedLooksNumeric);

      if (useNumeric) {
        // R6c-D/E: accept digits or uppercase Roman; lowercase Roman ONLY when the field has the explicit `\* roman` switch.
        hasNumericDynamic = true;
        bodyPattern += atom.allowLowerRoman
          ? '(?:\\d{1,5}|[ivxlcdmIVXLCDM]{1,6})'
          : '(?:\\d{1,5}|[IVXLCDM]{1,6})';
        minLen += 1;
        maxLen += 6;
      } else {
        hasGeneralDynamic = true;
        if (spec.purelyDynamic) {
          if (atom.cachedText && atom.cachedText.length > 40) {
            // R6c-E (Blocker 2 / F7): long wrapping cached field results can span multiple visual lines.
            singleSegmentOnly = false;
            if (atom.liveClockText) {
              bodyPattern += `(?:${escapeRegExp(atom.liveClockText)}|${escapeRegExp(atom.cachedText)})`;
              minLen += Math.min(atom.liveClockText.length, atom.cachedText.length);
              maxLen += Math.max(atom.liveClockText.length, atom.cachedText.length);
              continue;
            }
            const dynMin = Math.max(1, Math.floor(atom.cachedText.length * 0.65));
            const dynMax = Math.max(80, Math.ceil(atom.cachedText.length * 1.5));
            bodyPattern += `[\\s\\S]{${dynMin},${dynMax}}`;
            minLen += dynMin;
            maxLen += dynMax;
          } else {
            // Field-only DATE/TIME/non-numeric field paragraph: any non-empty single visual line.
            bodyPattern += '[^\\r\\n]{1,80}';
            minLen += 1;
            maxLen += 80;
          }
        } else {
          const dynMax = Math.max(40, atom.cachedText ? Math.ceil(atom.cachedText.length * 1.5) : 40);
          bodyPattern += `[\\s\\S]{0,${dynMax}}`;
          maxLen += dynMax;
        }
      }
      collectingPrefix = false;
    }
  }

  const bodyOnlyRegex = new RegExp(`^${bodyPattern}$`, 'u');
  const prefixPattern = allowLeadingLabel ? `(?:${AUTO_NUMBERING_PREFIX_PATTERN})?` : '';
  const fullRegex = new RegExp(`^${prefixPattern}${bodyPattern}$`, 'u');
  const specificity = exactLiteralChars * 4 + (hasNumericDynamic ? 2 : hasGeneralDynamic ? 1 : 0);

  return {
    spec,
    allowLeadingLabel,
    singleSegmentOnly,
    optional,
    isNumericDynamic: spec.purelyDynamic && hasNumericDynamic && !hasGeneralDynamic,
    ...(spec.purelyDynamic && cachedDynamicAcc.length > 0 ? { cachedDynamicText: cachedDynamicAcc } : {}),
    specificity,
    fullRegex,
    bodyOnlyRegex,
    minLen,
    maxLen,
    firstStaticChars,
    onlyUnencodable: totalStaticChars > 0 && totalStaticChars === totalUnencodableStaticChars && !spec.hasDynamicField,
  };
}

/**
 * Joins a sequence of visual segments, yielding the raw concatenation and (when a line wrap ends with
 * a hyphen `-` that could have been inserted by soft hyphenation) the de-hyphenated concatenation as well.
 */
function joinSegmentsCandidates(segs: readonly PdfLineSegment[]): string[] {
  if (segs.length === 1) return [segs[0].normText];
  let exact = segs[0].normText;
  let dehyphenated = segs[0].normText;
  let anyWrapHyphen = false;

  for (let i = 1; i < segs.length; i += 1) {
    const prev = segs[i - 1];
    const cur = segs[i];
    const isLineWrap =
      cur.pageNumber !== prev.pageNumber ||
      Math.abs((cur.y1 + cur.y2) / 2 - (prev.y1 + prev.y2) / 2) > Math.max(2.0, 0.35 * Math.max(cur.fontSizePt, prev.fontSizePt));

    exact += cur.normText;
    if (isLineWrap && dehyphenated.endsWith('-')) {
      anyWrapHyphen = true;
      dehyphenated = dehyphenated.slice(0, -1) + cur.normText;
    } else {
      dehyphenated += cur.normText;
    }
  }

  return anyWrapHyphen ? [exact, dehyphenated] : [exact];
}

function toUpperRoman(n: number): string {
  if (!Number.isInteger(n) || n <= 0 || n >= 4000) return '';
  const table: Array<[number, string]> = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
    [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let rem = n;
  let out = '';
  for (const [val, sym] of table) {
    while (rem >= val) {
      out += sym;
      rem -= val;
    }
  }
  return out;
}

function matchesSegmentsWhole(
  segs: readonly PdfLineSegment[],
  matcher: CompiledParagraphMatcher,
  pageNumberForPurelyDynamic?: number,
): 'none' | 'bodyOnly' | 'withLabel' {
  if (segs.length === 0) return 'none';
  if (matcher.singleSegmentOnly && segs.length > 1) return 'none';
  const candidates = joinSegmentsCandidates(segs);
  if (matcher.spec.purelyDynamic && pageNumberForPurelyDynamic !== undefined) {
    const dyn = matcher.spec.atoms.find((a): a is Extract<ParagraphAtom, { kind: 'dynamic' }> => a.kind === 'dynamic');
    if (dyn?.numeric && !dyn.hasNonNumericSwitch && dyn.fieldName === 'PAGE') {
      const arabic = String(pageNumberForPurelyDynamic);
      const upperRoman = toUpperRoman(pageNumberForPurelyDynamic);
      const lowerRoman = dyn.allowLowerRoman ? upperRoman.toLowerCase() : '';
      return candidates.some((c) => c === arabic || (upperRoman && c === upperRoman) || (lowerRoman && c === lowerRoman))
        ? 'bodyOnly'
        : 'none';
    }
  }
  for (const cand of candidates) {
    if (cand.length < matcher.minLen || cand.length > matcher.maxLen) continue;
    if (matcher.firstStaticChars && !cand.startsWith(matcher.firstStaticChars)) continue;
    if (matcher.bodyOnlyRegex.test(cand)) return 'bodyOnly';
    if (matcher.allowLeadingLabel && matcher.fullRegex.test(cand)) return 'withLabel';
  }
  return 'none';
}

/**
 * Tries to match `matcher` against a consecutive slice of `pool` starting at `startIdx`.
 * Enforces R6c-C (G): when a numbered/note paragraph has a standalone label segment on the same visual
 * line immediately before `startIdx`, it MUST consume that label segment (i.e. start at `startIdx - 1`),
 * never skipping it or letting a plain paragraph steal it.
 * Returns the end index (exclusive) if matched, or -1.
 */
function matchConsecutiveAt(
  pool: readonly PdfLineSegment[],
  startIdx: number,
  matcher: CompiledParagraphMatcher,
  pageNumberForPurelyDynamic?: number,
): number {
  const first = pool[startIdx];
  if (!first || first.role !== 'unassigned') return -1;

  // Quick prefix prune on first segment when no leading numbering label is allowed
  if (
    matcher.firstStaticChars &&
    !first.normText.startsWith(matcher.firstStaticChars.slice(0, Math.min(first.normText.length, matcher.firstStaticChars.length)))
  ) {
    return -1;
  }

  const hasPrecedingSameLineLabel =
    matcher.allowLeadingLabel && startIdx > 0 && isSameLinePrecedingLabel(pool[startIdx - 1], first);

  let accLen = 0;
  const maxAllowed = matcher.maxLen + 16; // small slack for wrap hyphens
  const slice: PdfLineSegment[] = [];
  const maxEnd = matcher.singleSegmentOnly ? startIdx + 1 : pool.length;

  for (let end = startIdx; end < maxEnd; end += 1) {
    const seg = pool[end];
    if (seg.role !== 'unassigned') break;
    slice.push(seg);
    accLen += seg.normText.length;

    if (accLen >= matcher.minLen) {
      const kind = matchesSegmentsWhole(slice, matcher, pageNumberForPurelyDynamic);
      if (kind !== 'none') {
        if (hasPrecedingSameLineLabel && kind === 'bodyOnly') {
          // R6c-C (G): refuse to match without consuming the same-line label segment before startIdx.
          return -1;
        }
        return end + 1;
      }
    }
    if (accLen > maxAllowed) break;
  }

  return -1;
}

/**
 * Checks whether `pool[idx..]` on the same page can be skipped when continuing a split body paragraph
 * across a page boundary: allowed ONLY if the segment belongs to page furniture (header, footer,
 * footnote, or repeated table header row), leaving those segments unassigned for their own stories.
 */
function isSkippablePageBoundaryRun(
  pageSegs: readonly PdfLineSegment[],
  fromIdx: number,
  furnitureMatchers: readonly CompiledParagraphMatcher[],
  pageNumber: number,
): number {
  for (const m of furnitureMatchers) {
    const end = matchConsecutiveAt(pageSegs, fromIdx, m, pageNumber);
    if (end !== -1) return end;
  }
  return -1;
}

/**
 * Attempts to match a single body paragraph that splits across a page break (`page p` -> `page p+1`),
 * consuming only the body lines on page `p` (at the end of page `p`'s body) and the continuation lines
 * at the start of page `p+1` (skipping furniture segments like footers, footnotes, headers, or repeated
 * `w:tblHeader` rows without consuming those skipped segments).
 */
function matchBodyParagraphAcrossPageBreak(
  pageSegments: readonly PdfLineSegment[][],
  startPageIdx: number,
  startSegIdx: number,
  matcher: CompiledParagraphMatcher,
  furnitureMatchers: readonly CompiledParagraphMatcher[],
): PdfLineSegment[] | null {
  const firstPage = pageSegments[startPageIdx];
  if (!firstPage || startSegIdx >= firstPage.length) return null;
  if (firstPage[startSegIdx].role !== 'unassigned') return null;

  // Quick prefix prune
  const firstText = firstPage[startSegIdx].normText;
  if (
    matcher.firstStaticChars &&
    !firstText.startsWith(matcher.firstStaticChars.slice(0, Math.min(firstText.length, matcher.firstStaticChars.length)))
  ) {
    return null;
  }

  const hasPrecedingSameLineLabel =
    matcher.allowLeadingLabel && startSegIdx > 0 && isSameLinePrecedingLabel(firstPage[startSegIdx - 1], firstPage[startSegIdx]);

  const collected: PdfLineSegment[] = [];
  let accLen = 0;
  const maxAllowed = matcher.maxLen + 16;

  // Walk page by page starting from (startPageIdx, startSegIdx)
  let p = startPageIdx;
  let i = startSegIdx;

  while (p < pageSegments.length && accLen <= maxAllowed) {
    const segs = pageSegments[p];
    const pageNum = segs[0]?.pageNumber ?? p + 1;

    // On continuation pages (p > startPageIdx), skip any leading header or repeated table-header furniture
    if (p > startPageIdx) {
      i = 0;
      while (i < segs.length) {
        if (segs[i].role !== 'unassigned') {
          i += 1;
          continue;
        }
        const skippedEnd = isSkippablePageBoundaryRun(segs, i, furnitureMatchers, pageNum);
        if (skippedEnd !== -1) {
          i = skippedEnd;
          continue;
        }
        break;
      }
    }

    // Consume consecutive unassigned segments on page p until either we match, hit furniture at page end, or exceed maxLen
    while (i < segs.length && accLen <= maxAllowed) {
      // On the current page, if we already have at least one segment collected AND the remaining tail of
      // page `p` consists solely of already-assigned furniture (footer / header) or unassigned footnotes/tblHeaders,
      // break to page p+1! Must be checked BEFORE rejecting seg.role !== 'unassigned'.
      if (collected.length > 0) {
        let tailPos = i;
        let tailAllFurniture = true;
        while (tailPos < segs.length) {
          if (segs[tailPos].role !== 'unassigned') {
            tailPos += 1;
            continue;
          }
          const skipEnd = isSkippablePageBoundaryRun(segs, tailPos, furnitureMatchers, pageNum);
          if (skipEnd !== -1) {
            tailPos = skipEnd;
            continue;
          }
          tailAllFurniture = false;
          break;
        }
        if (tailAllFurniture) {
          break; // advance to page p+1!
        }
      }

      const seg = segs[i];
      if (seg.role !== 'unassigned') return null;

      collected.push(seg);
      accLen += seg.normText.length;
      i += 1;

      if (accLen >= matcher.minLen) {
        const kind = matchesSegmentsWhole(collected, matcher);
        if (kind !== 'none') {
          if (hasPrecedingSameLineLabel && kind === 'bodyOnly') {
            return null;
          }
          return collected;
        }
      }
    }

    p += 1;
  }

  return null;
}

// ---------------------------------------------------------------------------
// Header/footer cross-part deduplication (R6c-C B2) & Monotonic optimal alignment (R6c-C C/G)
// ---------------------------------------------------------------------------

interface DeduplicatedHfMatcher {
  matcher: CompiledParagraphMatcher;
  partTypes: Set<'default' | 'first' | 'even'>;
  partNames: Set<string>;
  maxLeadingEmpty: number;
  maxTrailingEmpty: number;
}

function hfParagraphKey(spec: DocxParagraphSpec): string {
  if (spec.purelyDynamic) {
    const dyn = spec.atoms.find((a): a is Extract<ParagraphAtom, { kind: 'dynamic' }> => a.kind === 'dynamic');
    const optTag = spec.atoms.every((a) => a.kind !== 'dynamic' || (!a.cachedText && !a.alwaysRendered)) ? 'opt' : 'req';
    return `__PURELY_DYNAMIC__:${dyn?.fieldName ?? ''}:${dyn?.numeric && !dyn.hasNonNumericSwitch ? 'num' : 'gen'}:${dyn?.allowLowerRoman ? 'lr' : 'ur'}:${optTag}`;
  }
  return spec.atoms
    .map((a) => (a.kind === 'text' ? `T:${a.value}` : a.kind === 'sym' ? `S:${a.ch}` : a.kind === 'dynamic' ? 'D' : 'N'))
    .join('|');
}

/**
 * Deduplicates header (or footer) paragraphs that share identical text across DIFFERENT OOXML parts
 * (e.g. `titlePg` first header == default header, even == odd header, or section 1 == section 2 header),
 * while preserving multiplicity when a single part intentionally repeats the same paragraph twice.
 */
function deduplicateHfMatchers(
  specs: readonly DocxParagraphSpec[],
  unencodableChars: ReadonlySet<string>,
): DeduplicatedHfMatcher[] {
  const byKey = new Map<
    string,
    {
      sampleSpec: DocxParagraphSpec;
      maxPerPart: number;
      perPartCount: Map<string, number>;
      partTypes: Set<'default' | 'first' | 'even'>;
      partNames: Set<string>;
      maxLeadingEmpty: number;
      maxTrailingEmpty: number;
    }
  >();

  for (const spec of specs) {
    const key = hfParagraphKey(spec);
    let entry = byKey.get(key);
    if (!entry) {
      entry = {
        sampleSpec: spec,
        maxPerPart: 0,
        perPartCount: new Map(),
        partTypes: new Set(),
        partNames: new Set(),
        maxLeadingEmpty: 0,
        maxTrailingEmpty: 0,
      };
      byKey.set(key, entry);
    }
    const nextCount = (entry.perPartCount.get(spec.partName) ?? 0) + 1;
    entry.perPartCount.set(spec.partName, nextCount);
    if (nextCount > entry.maxPerPart) entry.maxPerPart = nextCount;
    const types = spec.hfTypes ?? [spec.hfType ?? 'default'];
    for (const t of types) entry.partTypes.add(t);
    entry.partNames.add(spec.partName);
    if ((spec.hfLeadingEmpty ?? 0) > entry.maxLeadingEmpty) entry.maxLeadingEmpty = spec.hfLeadingEmpty ?? 0;
    if ((spec.hfTrailingEmpty ?? 0) > entry.maxTrailingEmpty) entry.maxTrailingEmpty = spec.hfTrailingEmpty ?? 0;
  }

  const out: DeduplicatedHfMatcher[] = [];
  for (const entry of byKey.values()) {
    for (let k = 0; k < entry.maxPerPart; k += 1) {
      out.push({
        matcher: compileParagraphMatcher(entry.sampleSpec, unencodableChars),
        partTypes: entry.partTypes,
        partNames: entry.partNames,
        maxLeadingEmpty: entry.maxLeadingEmpty,
        maxTrailingEmpty: entry.maxTrailingEmpty,
      });
    }
  }
  return out;
}

interface AlignmentState {
  requiredMatched: number;
  optionalMatched: number;
  consumed: number;
  specificity: number;
  nodeIdx: number;
}

interface AlignmentNode {
  matcherIdx: number;
  segs: PdfLineSegment[];
  prevNodeIdx: number;
}

function isBetterState(a: AlignmentState, b: AlignmentState): boolean {
  if (a.requiredMatched !== b.requiredMatched) return a.requiredMatched > b.requiredMatched;
  if (a.optionalMatched !== b.optionalMatched) return a.optionalMatched > b.optionalMatched;
  if (a.consumed !== b.consumed) return a.consumed > b.consumed;
  return a.specificity > b.specificity;
}

/**
 * Matches an ordered list of story matchers (`body`, `footnote`, or `endnote`) monotonically against
 * the remaining unassigned segments in `pageSegments` — INCLUDING field-only paragraphs (`purelyDynamic`,
 * R6c-D/E) so their rendered line is always consumed and cannot satisfy a dropped paragraph.
 *
 * Uses an O(N) greedy forward pass first (zero overhead on valid documents). Whenever the greedy pass
 * leaves any required paragraph unmatched, falls back to exact maximum-cardinality monotonic alignment
 * (Fenwick-tree DP maximizing `(requiredMatched, optionalMatched, consumedSegmentCount, specificity)`)
 * so that:
 *   1. No valid full alignment is missed by greedy lookahead traps;
 *   2. Optional empty-cached dynamic fields consume their rendered line if present without ever being
 *      reported missing;
 *   3. When paragraphs are genuinely missing (e.g. a dropped duplicate paragraph as in rr1 case C, a
 *      dropped plain paragraph before a numbered item as in rr1 case G, a dropped sym-only paragraph
 *      before literal table cells as in fin1 case S1b, or a dropped literal paragraph next to a PAGE/DATE
 *      field as in fin2 cases T3/T4), the refusal quotes ONLY the paragraphs that actually went missing.
 */
function alignStoryOnUnassigned(
  matchers: readonly CompiledParagraphMatcher[],
  pageSegments: readonly PdfLineSegment[][],
  role: 'body' | 'footnote' | 'endnote',
  options: {
    allowCrossPageBreak: boolean;
    furnitureMatchers?: readonly CompiledParagraphMatcher[];
  },
): DocxParagraphSpec[] {
  // 1. Fast O(N) greedy forward pass (required matchers only)
  let curPage = 0;
  let curSeg = 0;
  const greedyMatchedSegs: PdfLineSegment[] = [];
  const greedyMissing: DocxParagraphSpec[] = [];

  for (const matcher of matchers) {
    if (matcher.optional) continue;

    let matchedSegs: PdfLineSegment[] | null = null;
    let nextPage = curPage;
    let nextSeg = curSeg;

    outer: for (let p = curPage; p < pageSegments.length; p += 1) {
      const segs = pageSegments[p];
      const startI = p === curPage ? curSeg : 0;
      for (let i = startI; i < segs.length; i += 1) {
        if (segs[i].role !== 'unassigned') continue;

        const end = matchConsecutiveAt(segs, i, matcher);
        if (end !== -1) {
          matchedSegs = segs.slice(i, end);
          nextPage = p;
          nextSeg = end;
          break outer;
        }

        if (options.allowCrossPageBreak && !matcher.singleSegmentOnly && p + 1 < pageSegments.length) {
          const splitSegs = matchBodyParagraphAcrossPageBreak(
            pageSegments,
            p,
            i,
            matcher,
            options.furnitureMatchers ?? [],
          );
          if (splitSegs) {
            matchedSegs = splitSegs;
            const lastSeg = splitSegs[splitSegs.length - 1];
            const lastPageIdx = lastSeg.pageNumber - 1;
            const lastIdxOnPage = pageSegments[lastPageIdx].indexOf(lastSeg);
            nextPage = lastPageIdx;
            nextSeg = lastIdxOnPage + 1;
            break outer;
          }
        }
      }
    }

    if (matchedSegs) {
      for (const s of matchedSegs) {
        s.role = role;
        greedyMatchedSegs.push(s);
      }
      curPage = nextPage;
      curSeg = nextSeg;
    } else {
      greedyMissing.push(matcher.spec);
    }
  }

  if (greedyMissing.length === 0) {
    return [];
  }

  // 2. Undo greedy marks and run exact monotonic DP alignment on all currently unassigned segments
  for (const s of greedyMatchedSegs) {
    s.role = 'unassigned';
  }

  const flatIndexBySegId = new Map<number, number>();
  let totalFlat = 0;
  for (let p = 0; p < pageSegments.length; p += 1) {
    for (const seg of pageSegments[p]) {
      if (seg.role === 'unassigned') {
        flatIndexBySegId.set(seg.id, totalFlat);
        totalFlat += 1;
      }
    }
  }

  // Collect candidate matches for each matcher
  interface Candidate {
    startFlat: number;
    endFlat: number;
    segs: PdfLineSegment[];
    specificityBonus: number;
  }
  const perMatcherCandidates: Candidate[][] = [];
  let totalCandidates = 0;
  const MAX_DP_CANDIDATES = 300_000;

  const computeCandidateBonus = (matcher: CompiledParagraphMatcher, segs: readonly PdfLineSegment[]): number => {
    if (matcher.optional || !matcher.spec.purelyDynamic) return 0;
    const candTexts = joinSegmentsCandidates(segs);
    const pageNum = segs[0]?.pageNumber ?? 1;
    const matchesCached =
      matcher.cachedDynamicText !== undefined && candTexts.some((t) => t === matcher.cachedDynamicText);
    const matchesNumericPage =
      matcher.isNumericDynamic &&
      candTexts.some((t) => t === String(pageNum) || t === toUpperRoman(pageNum));
    return matchesCached || matchesNumericPage ? 10_000 : 0;
  };

  for (let mIdx = 0; mIdx < matchers.length; mIdx += 1) {
    const matcher = matchers[mIdx];
    const cands: Candidate[] = [];
    for (let p = 0; p < pageSegments.length; p += 1) {
      const segs = pageSegments[p];
      for (let i = 0; i < segs.length; i += 1) {
        if (segs[i].role !== 'unassigned') continue;

        const end = matchConsecutiveAt(segs, i, matcher);
        if (end !== -1) {
          const matchedSlice = segs.slice(i, end);
          const startFlat = flatIndexBySegId.get(matchedSlice[0].id);
          const lastFlat = flatIndexBySegId.get(matchedSlice[matchedSlice.length - 1].id);
          if (startFlat !== undefined && lastFlat !== undefined) {
            cands.push({
              startFlat,
              endFlat: lastFlat + 1,
              segs: matchedSlice,
              specificityBonus: computeCandidateBonus(matcher, matchedSlice),
            });
          }
        } else if (options.allowCrossPageBreak && !matcher.singleSegmentOnly && p + 1 < pageSegments.length) {
          const splitSegs = matchBodyParagraphAcrossPageBreak(
            pageSegments,
            p,
            i,
            matcher,
            options.furnitureMatchers ?? [],
          );
          if (splitSegs) {
            const startFlat = flatIndexBySegId.get(splitSegs[0].id);
            const lastFlat = flatIndexBySegId.get(splitSegs[splitSegs.length - 1].id);
            if (startFlat !== undefined && lastFlat !== undefined) {
              cands.push({
                startFlat,
                endFlat: lastFlat + 1,
                segs: splitSegs,
                specificityBonus: computeCandidateBonus(matcher, splitSegs),
              });
            }
          }
        }
      }
    }
    totalCandidates += cands.length;
    perMatcherCandidates.push(cands);
    if (totalCandidates > MAX_DP_CANDIDATES) {
      // Safety fallback on pathological all-identical huge inputs: restore greedy result
      for (const s of greedyMatchedSegs) s.role = role;
      return greedyMissing;
    }
  }

  // Fenwick tree of size totalFlat + 1 (1-indexed: pos k in [0..totalFlat] maps to idx k + 1)
  const bitSize = totalFlat + 1;
  const emptyState: AlignmentState = { requiredMatched: 0, optionalMatched: 0, consumed: 0, specificity: 0, nodeIdx: -1 };
  const bit: AlignmentState[] = Array.from({ length: bitSize + 1 }, () => emptyState);
  const nodes: AlignmentNode[] = [];

  const bitQuery = (pos: number): AlignmentState => {
    let best = emptyState;
    for (let idx = pos + 1; idx > 0; idx -= idx & -idx) {
      if (isBetterState(bit[idx], best)) best = bit[idx];
    }
    return best;
  };

  const bitUpdate = (pos: number, state: AlignmentState): void => {
    for (let idx = pos + 1; idx <= bitSize; idx += idx & -idx) {
      if (isBetterState(state, bit[idx])) bit[idx] = state;
    }
  };

  for (let mIdx = 0; mIdx < matchers.length; mIdx += 1) {
    const cands = perMatcherCandidates[mIdx];
    if (cands.length === 0) continue;
    const matcher = matchers[mIdx];
    const specWeight = matcher.specificity;
    const reqInc = matcher.optional ? 0 : 1;
    const optInc = matcher.optional ? 1 : 0;

    // Query all candidate predecessors BEFORE updating the BIT so matcher mIdx is used at most once
    const transitions: Array<{ endFlat: number; state: AlignmentState }> = [];
    for (const c of cands) {
      const prev = bitQuery(c.startFlat);
      const nodeIdx = nodes.length;
      nodes.push({ matcherIdx: mIdx, segs: c.segs, prevNodeIdx: prev.nodeIdx });
      transitions.push({
        endFlat: c.endFlat,
        state: {
          requiredMatched: prev.requiredMatched + reqInc,
          optionalMatched: prev.optionalMatched + optInc,
          consumed: prev.consumed + c.segs.length,
          specificity: prev.specificity + specWeight + c.specificityBonus,
          nodeIdx,
        },
      });
    }
    for (const t of transitions) {
      bitUpdate(t.endFlat, t.state);
    }
  }

  const bestFinal = bitQuery(totalFlat);
  const matchedMatcherIndices = new Set<number>();
  let cursor = bestFinal.nodeIdx;
  while (cursor !== -1) {
    const node = nodes[cursor];
    matchedMatcherIndices.add(node.matcherIdx);
    for (const s of node.segs) s.role = role;
    cursor = node.prevNodeIdx;
  }

  const missingSpecs: DocxParagraphSpec[] = [];
  for (let mIdx = 0; mIdx < matchers.length; mIdx += 1) {
    if (!matchers[mIdx].optional && !matchedMatcherIndices.has(mIdx)) {
      missingSpecs.push(matchers[mIdx].spec);
    }
  }
  return missingSpecs;
}

// ---------------------------------------------------------------------------
// Unified Guard 1 (completeness + classification) & Guard 3 (overlap)
// ---------------------------------------------------------------------------

export interface Guard1And3Result {
  completeness: {
    passed: boolean;
    missingCount: number;
    missingQuotes: string[];
    reason: string | null;
  };
  overlap: {
    overlapPages: number[];
    hasHeaderOverlap: boolean;
    hasFooterOverlap: boolean;
    warning: string | null;
  };
  unencodableOnlyQuotes: string[];
  pageSegments: PdfLineSegment[][];
}

interface PageSectionMapping {
  sectionIdx: number;
  pageInSection: number;
}

/**
 * Cheap read-only mapping of PDF pages -> `(sectionIdx, pageInSection)` for multi-section documents
 * (`stories.sectionCount > 1`). Uses unique-to-one-section non-header/footer body paragraphs so
 * header/footer text cannot confuse section detection, enforces monotonicity across pages, and
 * leaves ambiguous/mixed pages as `null` for safe margin-band fallback.
 */
function mapPagesToSections(
  pageSegments: readonly PdfLineSegment[][],
  bodyMatchers: readonly CompiledParagraphMatcher[],
  dedupHeaders: readonly DeduplicatedHfMatcher[],
  dedupFooters: readonly DeduplicatedHfMatcher[],
): Array<PageSectionMapping | null> {
  const numPages = pageSegments.length;
  if (numPages === 0) return [];
  const pageSection: Array<number | null> = new Array(numPages).fill(null);

  const hfNormTexts: string[] = [];
  for (const h of [...dedupHeaders, ...dedupFooters]) {
    if (h.matcher.spec.purelyDynamic) continue;
    const norm = h.matcher.spec.segments.join('');
    if (norm.length > 0) hfNormTexts.push(norm);
  }

  const sectionsByKey = new Map<string, Set<number>>();
  const candidateAnchors: Array<{ matcher: CompiledParagraphMatcher; key: string; sectionIdx: number }> = [];
  for (const m of bodyMatchers) {
    if (m.spec.sectionIndex === undefined) continue;
    if (m.spec.purelyDynamic || m.onlyUnencodable || m.spec.inTableHeader) continue;
    const key = m.spec.segments.join('');
    if (key.length < 2) continue;
    let set = sectionsByKey.get(key);
    if (!set) {
      set = new Set();
      sectionsByKey.set(key, set);
    }
    set.add(m.spec.sectionIndex);
    candidateAnchors.push({ matcher: m, key, sectionIdx: m.spec.sectionIndex });
  }

  const uniqueAnchors = candidateAnchors.filter(
    (a) =>
      sectionsByKey.get(a.key)?.size === 1 &&
      !hfNormTexts.some(
        (hf) => hf === a.key || (hf.length >= 4 && a.key.includes(hf)) || (a.key.length >= 4 && hf.includes(a.key)),
      ),
  );

  for (let p = 0; p < numPages; p += 1) {
    const segs = pageSegments[p];
    if (segs.length === 0) continue;
    const votes = new Map<number, number>();
    for (const anchor of uniqueAnchors) {
      for (let i = 0; i < segs.length; i += 1) {
        if (matchConsecutiveAt(segs, i, anchor.matcher) !== -1) {
          votes.set(anchor.sectionIdx, (votes.get(anchor.sectionIdx) ?? 0) + 1);
          break;
        }
      }
    }
    if (votes.size === 1) {
      pageSection[p] = [...votes.keys()][0];
    }
  }

  // Enforce monotonic non-decreasing section order across pages.
  let maxSeen = -1;
  for (let p = 0; p < numPages; p += 1) {
    const s = pageSection[p];
    if (s !== null) {
      if (s < maxSeen) pageSection[p] = null;
      else maxSeen = s;
    }
  }

  // Fill gaps sandwiched between identical mapped section indices.
  for (let p = 0; p < numPages; p += 1) {
    if (pageSection[p] !== null) continue;
    let left: number | null = null;
    for (let l = p - 1; l >= 0; l -= 1) {
      if (pageSection[l] !== null) {
        left = pageSection[l];
        break;
      }
    }
    let right: number | null = null;
    for (let r = p + 1; r < numPages; r += 1) {
      if (pageSection[r] !== null) {
        right = pageSection[r];
        break;
      }
    }
    if (left !== null && left === right) {
      pageSection[p] = left;
    }
  }

  const out: Array<PageSectionMapping | null> = new Array(numPages).fill(null);
  let prevSection: number | null = null;
  let pageInSection = 0;
  for (let p = 0; p < numPages; p += 1) {
    const s = pageSection[p];
    if (s === null) {
      prevSection = null;
      pageInSection = 0;
      continue;
    }
    if (s !== prevSection) {
      pageInSection = 1;
      prevSection = s;
    } else {
      pageInSection += 1;
    }
    out[p] = { sectionIdx: s, pageInSection };
  }
  return out;
}

export function runLineAlignedGuards(
  pages: readonly ExtractedPdfPage[],
  stories: DocxStories,
  unencodableCodePoints: ReadonlySet<number>,
): Guard1And3Result {
  const unencodableChars = new Set([...unencodableCodePoints].map((cp) => String.fromCodePoint(cp)));
  const pageSegments = buildPdfLineSegments(pages);
  const pageHeights = pages.map((p) => p.heightPt);

  // Compile matchers for every story; deduplicate identical headers/footers across different parts (R6c-C B2).
  const bodyMatchers = stories.body.map((s) => compileParagraphMatcher(s, unencodableChars));
  const footnoteMatchers = stories.footnotes.map((s) => compileParagraphMatcher(s, unencodableChars));
  const endnoteMatchers = stories.endnotes.map((s) => compileParagraphMatcher(s, unencodableChars));
  const dedupHeaders = deduplicateHfMatchers(stories.headers, unencodableChars);
  const dedupFooters = deduplicateHfMatchers(stories.footers, unencodableChars);
  const tblHeaderMatchers = stories.tableHeaders.map((s) => compileParagraphMatcher(s, unencodableChars));

  // Collect paragraphs that consist ONLY of unencodable characters (Should-fix #3)
  const unencodableOnlyQuotes: string[] = [];
  for (const m of [
    ...bodyMatchers,
    ...footnoteMatchers,
    ...endnoteMatchers,
    ...dedupHeaders.map((h) => h.matcher),
    ...dedupFooters.map((f) => f.matcher),
  ]) {
    if (m.onlyUnencodable) {
      unencodableOnlyQuotes.push(formatMissingSpecQuote(m.spec));
    }
  }

  // 1. R6c-C/D/E Header & Footer matching BEFORE body, page by page:
  //    - Single-section docs (`sectionCount <= 1`): exact part-type filter (`first` / `even` / `default`)
  //      + topmost in top half (`y1 < pageHeightPt / 2`) for headers / bottommost in bottom half
  //      (`y2 >= pageHeightPt / 2`) for footers. No brittle margin geometry band, so headers/footers
  //      pushed below top/bottom margin (d4) or below a tall letterhead logo (d5) are classified as
  //      headers/footers and reach confirmable Guard 3 `layout_warnings` instead of false `incomplete_text`.
  //    - Multi-section docs (`sectionCount > 1`): map pages -> `(sectionIdx, pageInSection)` via unique
  //      non-HF body anchors and match the section's exact active header/footer part in top/bottom half;
  //      on any page whose section is unknown, try inside the margin band first and retry without the
  //      band (top/bottom half) if any required entry remains unmatched.
  const matchedHeaders = new Set<CompiledParagraphMatcher>();
  const matchedFooters = new Set<CompiledParagraphMatcher>();

  const activeHfTypeForSingleSection = (
    physicalPageNumber: number,
    displayedPageNumber: number,
  ): 'default' | 'first' | 'even' => {
    if (stories.hasTitlePg && physicalPageNumber === 1) return 'first';
    if (stories.hasEvenAndOddHeaders && displayedPageNumber % 2 === 0) return 'even';
    return 'default';
  };

  const matchHfOnPage = (
    segs: PdfLineSegment[],
    displayedPageNumber: number | undefined,
    pageHeightPt: number,
    entries: readonly DeduplicatedHfMatcher[],
    role: 'header' | 'footer',
    matchedSet: Set<CompiledParagraphMatcher>,
    options: {
      filterPartType?: 'default' | 'first' | 'even';
      filterPartName?: string;
      useMarginBand: boolean;
      onlyUnmatched?: boolean;
    },
  ) => {
    const MARGIN_INSET_PT = 1.5;
    const EMPTY_PARA_ALLOWANCE_PT = 18;
    const CONTIGUOUS_BLOCK_GAP_PT = 24;
    const halfPageY = pageHeightPt / 2;

    const orderedEntries = role === 'footer' ? [...entries].reverse() : entries;
    let headerBlockBottomY = stories.topMarginPt - MARGIN_INSET_PT;
    let footerBlockTopY = pageHeightPt - stories.bottomMarginPt + MARGIN_INSET_PT;

    for (const entry of orderedEntries) {
      const { matcher, partTypes, partNames } = entry;
      if (matcher.optional) continue;
      if (options.onlyUnmatched && matchedSet.has(matcher)) continue;
      if (options.filterPartName !== undefined) {
        if (!partNames.has(options.filterPartName)) continue;
      } else if (options.filterPartType !== undefined) {
        if (!partTypes.has(options.filterPartType)) continue;
      }

      const headerLimitY = options.useMarginBand
        ? Math.max(
            headerBlockBottomY,
            stories.topMarginPt - MARGIN_INSET_PT + entry.maxLeadingEmpty * EMPTY_PARA_ALLOWANCE_PT,
          )
        : halfPageY;
      const footerLimitY = options.useMarginBand
        ? Math.min(
            footerBlockTopY,
            pageHeightPt - stories.bottomMarginPt + MARGIN_INSET_PT - entry.maxTrailingEmpty * EMPTY_PARA_ALLOWANCE_PT,
          )
        : halfPageY;

      let bestStart = -1;
      let bestEnd = -1;
      let bestMetric = role === 'header' ? Infinity : -Infinity;

      for (let i = 0; i < segs.length; i += 1) {
        if (segs[i].role !== 'unassigned') continue;
        if (role === 'header' && segs[i].y1 >= headerLimitY) continue;

        const end = matchConsecutiveAt(segs, i, matcher, displayedPageNumber);
        if (end === -1) continue;

        if (role === 'header') {
          let minY1 = Infinity;
          for (let k = i; k < end; k += 1) {
            if (segs[k].y1 < minY1) minY1 = segs[k].y1;
          }
          if (minY1 >= headerLimitY) continue;
          if (minY1 < bestMetric) {
            bestMetric = minY1;
            bestStart = i;
            bestEnd = end;
          }
        } else {
          let maxY2 = -Infinity;
          for (let k = i; k < end; k += 1) {
            if (segs[k].y2 > maxY2) maxY2 = segs[k].y2;
          }
          if (options.useMarginBand ? maxY2 <= footerLimitY : maxY2 < footerLimitY) continue;
          if (maxY2 >= bestMetric) {
            bestMetric = maxY2;
            bestStart = i;
            bestEnd = end;
          }
        }
      }

      if (bestStart !== -1) {
        for (let k = bestStart; k < bestEnd; k += 1) segs[k].role = role;
        matchedSet.add(matcher);
        if (options.useMarginBand) {
          if (role === 'header') {
            let runMaxY2 = -Infinity;
            for (let k = bestStart; k < bestEnd; k += 1) {
              if (segs[k].y2 > runMaxY2) runMaxY2 = segs[k].y2;
            }
            headerBlockBottomY = Math.max(headerBlockBottomY, runMaxY2 + CONTIGUOUS_BLOCK_GAP_PT);
          } else {
            let runMinY1 = Infinity;
            for (let k = bestStart; k < bestEnd; k += 1) {
              if (segs[k].y1 < runMinY1) runMinY1 = segs[k].y1;
            }
            footerBlockTopY = Math.min(footerBlockTopY, runMinY1 - CONTIGUOUS_BLOCK_GAP_PT);
          }
        }
      }
    }
  };

  /**
   * On a mapped page whose section start or displayed-page parity is uncertain (R6c-G), probes the
   * union of that section's allowed parts (`first`, `default`, `even`) without mutating segments and
   * returns the single winning part whose topmost header (smallest `y1` in top half) or bottommost
   * footer (largest `y2` in bottom half) matches on this page. Choosing at most one part per page
   * guarantees an inactive part cannot steal body text equal to another part's header (e.g. `e1` P3c).
   */
  const selectBestCandidatePartOnUncertainPage = (
    segs: readonly PdfLineSegment[],
    pageHeightPt: number,
    entries: readonly DeduplicatedHfMatcher[],
    role: 'header' | 'footer',
    candidateParts: readonly string[],
  ): string | undefined => {
    if (candidateParts.length === 0) return undefined;
    if (candidateParts.length === 1) return candidateParts[0];
    const halfPageY = pageHeightPt / 2;
    let winningPart: string | undefined;
    let winningMetric = role === 'header' ? Infinity : -Infinity;

    for (const partName of candidateParts) {
      let partMetric = role === 'header' ? Infinity : -Infinity;
      for (const entry of entries) {
        if (entry.matcher.optional || !entry.partNames.has(partName)) continue;
        for (let i = 0; i < segs.length; i += 1) {
          if (segs[i].role !== 'unassigned') continue;
          if (role === 'header' && segs[i].y1 >= halfPageY) continue;
          const end = matchConsecutiveAt(segs, i, entry.matcher, undefined);
          if (end === -1) continue;
          if (role === 'header') {
            let minY1 = Infinity;
            for (let k = i; k < end; k += 1) {
              if (segs[k].y1 < minY1) minY1 = segs[k].y1;
            }
            if (minY1 < halfPageY && minY1 < partMetric) partMetric = minY1;
          } else {
            let maxY2 = -Infinity;
            for (let k = i; k < end; k += 1) {
              if (segs[k].y2 > maxY2) maxY2 = segs[k].y2;
            }
            if (maxY2 >= halfPageY && maxY2 > partMetric) partMetric = maxY2;
          }
        }
      }
      if (role === 'header' ? partMetric < winningMetric : partMetric > winningMetric) {
        winningMetric = partMetric;
        winningPart = partName;
      }
    }
    return winningPart;
  };

  const isMultiSection = stories.sectionCount > 1 && stories.sections.length > 1;
  const pageSectionMap = isMultiSection
    ? mapPagesToSections(pageSegments, bodyMatchers, dedupHeaders, dedupFooters)
    : null;

  // R6c-G: Identify multi-section sections whose start page or displayed-page parity is uncertain
  // (e.g. unmapped pages precede the section's first mapped page, or a prior section was uncertain
  // and this section continues its numbering without an explicit `pgNumType/@w:start`).
  const uncertainSections = new Set<number>();
  if (isMultiSection && pageSectionMap) {
    const firstMappedPageBySection = new Map<number, number>();
    for (let p = 0; p < pageSectionMap.length; p += 1) {
      const m = pageSectionMap[p];
      if (m !== null && !firstMappedPageBySection.has(m.sectionIdx)) {
        firstMappedPageBySection.set(m.sectionIdx, p);
      }
    }
    let runningPageCountExact = true;
    for (let s = 0; s < stories.sections.length; s += 1) {
      const firstP = firstMappedPageBySection.get(s);
      if (firstP === undefined) {
        runningPageCountExact = false;
        continue;
      }
      const startKnown =
        s === 0
          ? firstP === 0
          : firstP > 0 && pageSectionMap[firstP - 1]?.sectionIdx === s - 1;
      if (!startKnown) {
        uncertainSections.add(s);
        runningPageCountExact = false;
      } else if (stories.sections[s].pgNumStart !== undefined) {
        runningPageCountExact = true;
      } else if (!runningPageCountExact && stories.hasEvenAndOddHeaders) {
        uncertainSections.add(s);
      }
    }
  }

  const unknownSectionPages: number[] = [];
  const activeSingleSectionTypes = new Set<'default' | 'first' | 'even'>();
  const activeHeaderPartsOnMappedPages = new Set<string>();
  const activeFooterPartsOnMappedPages = new Set<string>();
  const uncertainSectionMappedPages = new Map<number, number>();
  const restartedSections = new Set<number>();
  let runningDisplayedPage = 0;

  for (let p = 0; p < pageSegments.length; p += 1) {
    const segs = pageSegments[p];
    const pageNumber = pages[p]?.pageNumber ?? p + 1;
    const heightPt = pageHeights[p] ?? 841.89;

    if (!isMultiSection) {
      const sec0 = stories.sections[0];
      const displayedPageNumber =
        sec0?.pgNumStart !== undefined ? sec0.pgNumStart + pageNumber - 1 : pageNumber;
      const activeType = activeHfTypeForSingleSection(pageNumber, displayedPageNumber);
      activeSingleSectionTypes.add(activeType);
      matchHfOnPage(segs, displayedPageNumber, heightPt, dedupHeaders, 'header', matchedHeaders, {
        filterPartType: activeType,
        useMarginBand: false,
      });
      matchHfOnPage(segs, displayedPageNumber, heightPt, dedupFooters, 'footer', matchedFooters, {
        filterPartType: activeType,
        useMarginBand: false,
      });
    } else {
      const mapping = pageSectionMap![p];
      if (mapping !== null && stories.sections[mapping.sectionIdx]) {
        const sec = stories.sections[mapping.sectionIdx];
        if (uncertainSections.has(mapping.sectionIdx)) {
          // Uncertain section start/parity: do NOT restart counter; select the single winning part
          // from the union of this section's allowed parts (`first`, `default`, `even`).
          // Requiredness for uncertain sections is computed from mapped page count below, not from
          // whichever part happened to win on a page (R6c-H).
          uncertainSectionMappedPages.set(
            mapping.sectionIdx,
            (uncertainSectionMappedPages.get(mapping.sectionIdx) ?? 0) + 1,
          );
          runningDisplayedPage = p === 0 ? (sec.pgNumStart ?? 1) : runningDisplayedPage + 1;
          const allowedTypes: Array<'first' | 'default' | 'even'> = ['default'];
          if (sec.titlePg) allowedTypes.push('first');
          if (stories.hasEvenAndOddHeaders) allowedTypes.push('even');

          const candidateHeaderParts = [
            ...new Set(allowedTypes.map((t) => sec.headersByType[t]).filter((x): x is string => Boolean(x))),
          ];
          const winningHeaderPart = selectBestCandidatePartOnUncertainPage(
            segs,
            heightPt,
            dedupHeaders,
            'header',
            candidateHeaderParts,
          );
          if (winningHeaderPart) {
            matchHfOnPage(segs, undefined, heightPt, dedupHeaders, 'header', matchedHeaders, {
              filterPartName: winningHeaderPart,
              useMarginBand: false,
            });
          }

          const candidateFooterParts = [
            ...new Set(allowedTypes.map((t) => sec.footersByType[t]).filter((x): x is string => Boolean(x))),
          ];
          const winningFooterPart = selectBestCandidatePartOnUncertainPage(
            segs,
            heightPt,
            dedupFooters,
            'footer',
            candidateFooterParts,
          );
          if (winningFooterPart) {
            matchHfOnPage(segs, undefined, heightPt, dedupFooters, 'footer', matchedFooters, {
              filterPartName: winningFooterPart,
              useMarginBand: false,
            });
          }
        } else {
          if (p === 0) {
            runningDisplayedPage = sec.pgNumStart ?? 1;
            restartedSections.add(mapping.sectionIdx);
          } else if (
            mapping.pageInSection === 1 &&
            sec.pgNumStart !== undefined &&
            !restartedSections.has(mapping.sectionIdx)
          ) {
            runningDisplayedPage = sec.pgNumStart;
            restartedSections.add(mapping.sectionIdx);
          } else {
            runningDisplayedPage += 1;
          }
          const displayedPageNumber = runningDisplayedPage;
          const activeType: 'default' | 'first' | 'even' =
            mapping.pageInSection === 1 && sec.titlePg
              ? 'first'
              : stories.hasEvenAndOddHeaders && displayedPageNumber % 2 === 0
                ? 'even'
                : 'default';
          const activeHeaderPart = sec.headersByType[activeType];
          const activeFooterPart = sec.footersByType[activeType];
          if (activeHeaderPart) {
            activeHeaderPartsOnMappedPages.add(activeHeaderPart);
            matchHfOnPage(segs, displayedPageNumber, heightPt, dedupHeaders, 'header', matchedHeaders, {
              filterPartName: activeHeaderPart,
              useMarginBand: false,
            });
          }
          if (activeFooterPart) {
            activeFooterPartsOnMappedPages.add(activeFooterPart);
            matchHfOnPage(segs, displayedPageNumber, heightPt, dedupFooters, 'footer', matchedFooters, {
              filterPartName: activeFooterPart,
              useMarginBand: false,
            });
          }
        }
      } else {
        if (p === 0) {
          runningDisplayedPage = stories.sections[0]?.pgNumStart ?? 1;
          restartedSections.add(0);
        } else {
          runningDisplayedPage += 1;
        }
        unknownSectionPages.push(p);
        matchHfOnPage(segs, undefined, heightPt, dedupHeaders, 'header', matchedHeaders, {
          useMarginBand: true,
        });
        matchHfOnPage(segs, undefined, heightPt, dedupFooters, 'footer', matchedFooters, {
          useMarginBand: true,
        });
      }
    }
  }

  // R6c-H: Populate required header/footer parts for uncertain sections from their mapped page count
  // (never from whichever part happened to win on a page), preventing false passes when a section's
  // even/first/default part is completely blank in the PDF while all pages are mapped (`g2.mts` H1/H2).
  for (const [sectionIdx, mappedCount] of uncertainSectionMappedPages) {
    const sec = stories.sections[sectionIdx];
    if (!sec || mappedCount <= 0) continue;
    const addReqType = (t: 'first' | 'default' | 'even') => {
      const hp = sec.headersByType[t];
      if (hp) activeHeaderPartsOnMappedPages.add(hp);
      const fp = sec.footersByType[t];
      if (fp) activeFooterPartsOnMappedPages.add(fp);
    };
    if (sec.titlePg && mappedCount >= 1) {
      addReqType('first');
    }
    if (stories.hasEvenAndOddHeaders) {
      if (mappedCount >= (sec.titlePg ? 3 : 2)) {
        addReqType('default');
        addReqType('even');
      } else {
        if (sec.headersByType.default && sec.headersByType.default === sec.headersByType.even) {
          activeHeaderPartsOnMappedPages.add(sec.headersByType.default);
        }
        if (sec.footersByType.default && sec.footersByType.default === sec.footersByType.even) {
          activeFooterPartsOnMappedPages.add(sec.footersByType.default);
        }
      }
    } else if (!sec.titlePg || mappedCount >= 2) {
      addReqType('default');
    }
  }

  const pageCount = pages.length;
  const allMultiPagesMapped = isMultiSection && unknownSectionPages.length === 0;
  const isHfEntryRequired = (entry: DeduplicatedHfMatcher, role: 'header' | 'footer'): boolean => {
    if (entry.matcher.spec.purelyDynamic) return false;
    if (!isMultiSection) {
      for (const t of entry.partTypes) {
        if (activeSingleSectionTypes.has(t)) return true;
      }
      return false;
    }
    if (allMultiPagesMapped) {
      const activeSet = role === 'header' ? activeHeaderPartsOnMappedPages : activeFooterPartsOnMappedPages;
      for (const part of entry.partNames) {
        if (activeSet.has(part)) return true;
      }
      return false;
    }
    for (const t of entry.partTypes) {
      if (t === 'first') return true;
      if (t === 'even' && pageCount >= 2) return true;
      if (t === 'default' && (!stories.hasTitlePg || pageCount >= 2)) return true;
    }
    return false;
  };

  // Multi-section fallback: if any required header/footer still matched on 0 pages and we had
  // unknown-section pages, retry those unmatched entries without the margin band (top/bottom half)
  // before body alignment so below-margin headers/footers on unmapped pages are never falsely refused.
  if (unknownSectionPages.length > 0) {
    const hasUnmatchedHeader = dedupHeaders.some((e) => isHfEntryRequired(e, 'header') && !matchedHeaders.has(e.matcher));
    const hasUnmatchedFooter = dedupFooters.some((e) => isHfEntryRequired(e, 'footer') && !matchedFooters.has(e.matcher));
    if (hasUnmatchedHeader || hasUnmatchedFooter) {
      for (const p of unknownSectionPages) {
        const segs = pageSegments[p];
        const heightPt = pageHeights[p] ?? 841.89;
        if (hasUnmatchedHeader) {
          matchHfOnPage(segs, undefined, heightPt, dedupHeaders, 'header', matchedHeaders, {
            useMarginBand: false,
            onlyUnmatched: true,
          });
        }
        if (hasUnmatchedFooter) {
          matchHfOnPage(segs, undefined, heightPt, dedupFooters, 'footer', matchedFooters, {
            useMarginBand: false,
            onlyUnmatched: true,
          });
        }
      }
    }
  }

  // 2. Match BODY paragraphs ONLY on remaining unassigned segments (headers/footers already consumed).
  const furnitureMatchers = [...footnoteMatchers, ...tblHeaderMatchers];
  const missingBody = alignStoryOnUnassigned(bodyMatchers, pageSegments, 'body', {
    allowCrossPageBreak: true,
    furnitureMatchers,
  });

  // 3. Match FOOTNOTES in document reference order on remaining unassigned segments.
  const missingFootnotes = alignStoryOnUnassigned(footnoteMatchers, pageSegments, 'footnote', {
    allowCrossPageBreak: false,
  });

  // 4. Match ENDNOTES in document reference order on remaining unassigned segments.
  const missingEndnotes = alignStoryOnUnassigned(endnoteMatchers, pageSegments, 'endnote', {
    allowCrossPageBreak: false,
  });

  // 5. Verify every required deduplicated header/footer matcher matched on at least one page.
  const missingHeaders: DocxParagraphSpec[] = [];
  for (const entry of dedupHeaders) {
    if (isHfEntryRequired(entry, 'header') && !matchedHeaders.has(entry.matcher)) {
      missingHeaders.push(entry.matcher.spec);
    }
  }
  const missingFooters: DocxParagraphSpec[] = [];
  for (const entry of dedupFooters) {
    if (isHfEntryRequired(entry, 'footer') && !matchedFooters.has(entry.matcher)) {
      missingFooters.push(entry.matcher.spec);
    }
  }

  const missing: DocxParagraphSpec[] = [
    ...missingBody,
    ...missingFootnotes,
    ...missingEndnotes,
    ...missingHeaders,
    ...missingFooters,
  ];

  // Build Guard 1 result
  let completeness: Guard1And3Result['completeness'];
  if (missing.length === 0) {
    completeness = { passed: true, missingCount: 0, missingQuotes: [], reason: null };
  } else {
    const quotes = missing.slice(0, 2).map((m) => formatMissingSpecQuote(m));
    const reason =
      missing.length === 1
        ? `Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („${quotes[0]}”). Plik PDF nie został zapisany.`
        : `Odmowa zapisu PDF: w wygenerowanym pliku brakuje ${missing.length} akapitów z dokumentu (m.in. „${quotes[0]}”, „${quotes[1]}”). Plik PDF nie został zapisany.`;
    completeness = { passed: false, missingCount: missing.length, missingQuotes: quotes, reason };
  }

  // 5. Guard 3: Header/footer overlap using ONLY Guard 1 classifications and real PDF bboxes!
  const overlap = computeHeaderFooterOverlap(pageSegments);

  return {
    completeness,
    overlap,
    unencodableOnlyQuotes,
    pageSegments,
  };
}

function rectsIntersect2D(
  a: { x1: number; y1: number; x2: number; y2: number },
  b: { x1: number; y1: number; x2: number; y2: number },
  eps = 0.5,
): boolean {
  return a.x1 < b.x2 - eps && a.x2 > b.x1 + eps && a.y1 < b.y2 - eps && a.y2 > b.y1 + eps;
}

export function formatOverlapWarning(
  overlapPages: readonly number[],
  hasHeaderOverlap: boolean,
  hasFooterOverlap: boolean,
): string | null {
  if (overlapPages.length === 0) return null;
  const subject =
    hasHeaderOverlap && hasFooterOverlap
      ? 'nagłówek lub stopka nachodzą'
      : hasHeaderOverlap
        ? 'nagłówek nachodzi'
        : 'stopka nachodzi';
  const pagesLabel =
    overlapPages.length === 1 ? `na stronie ${overlapPages[0]}` : `na stronach: ${overlapPages.join(', ')}`;
  return `Ostrzeżenie: ${subject} na treść dokumentu ${pagesLabel}. Potwierdź zapis mimo to, aby utworzyć plik PDF.`;
}

export function computeHeaderFooterOverlap(pageSegments: readonly PdfLineSegment[][]): {
  overlapPages: number[];
  hasHeaderOverlap: boolean;
  hasFooterOverlap: boolean;
  warning: string | null;
} {
  const EPS = 0.5;
  const overlapPages: number[] = [];
  let hasHeaderOverlap = false;
  let hasFooterOverlap = false;

  for (const segs of pageSegments) {
    if (segs.length === 0) continue;
    const pageNumber = segs[0].pageNumber;
    const headerSegs = segs.filter((s) => s.role === 'header');
    const footerSegs = segs.filter((s) => s.role === 'footer');
    // Body lines include matched body, footnotes, endnotes, and repeated table headers (unassigned)
    const bodySegs = segs.filter((s) => s.role !== 'header' && s.role !== 'footer');

    if (bodySegs.length === 0 || (headerSegs.length === 0 && footerSegs.length === 0)) continue;

    const minBodyY1 = Math.min(...bodySegs.map((b) => b.y1));
    const maxBodyY2 = Math.max(...bodySegs.map((b) => b.y2));

    let pageHeaderHit = false;
    for (const h of headerSegs) {
      if (h.y2 > minBodyY1 + EPS || bodySegs.some((b) => rectsIntersect2D(h, b, EPS))) {
        pageHeaderHit = true;
        break;
      }
    }

    let pageFooterHit = false;
    for (const f of footerSegs) {
      if (f.y1 < maxBodyY2 - EPS || bodySegs.some((b) => rectsIntersect2D(f, b, EPS))) {
        pageFooterHit = true;
        break;
      }
    }

    if (pageHeaderHit || pageFooterHit) {
      if (pageHeaderHit) hasHeaderOverlap = true;
      if (pageFooterHit) hasFooterOverlap = true;
      overlapPages.push(pageNumber);
    }
  }

  return {
    overlapPages,
    hasHeaderOverlap,
    hasFooterOverlap,
    warning: formatOverlapWarning(overlapPages, hasHeaderOverlap, hasFooterOverlap),
  };
}

// ---------------------------------------------------------------------------
// Guard 2: Unencodable / unsupported glyphs warning (Polish descriptions)
// ---------------------------------------------------------------------------

export function buildGlyphWarning(
  diagnostics: PdfEngineDiagnostics,
  unencodableOnlyQuotes: readonly string[] = [],
): {
  unencodable: PdfUnencodableChar[];
  unsupported: PdfUnsupportedItem[];
  warning: string | null;
} {
  const seenCp = new Set<number>();
  const unencodable: PdfUnencodableChar[] = [];
  for (const item of diagnostics.unencodable) {
    if (seenCp.has(item.codePoint)) continue;
    seenCp.add(item.codePoint);
    unencodable.push({
      codePoint: item.codePoint,
      hex: formatCodePointHex(item.codePoint),
      display: formatUnencodableChar(item.codePoint),
      family: item.family,
      weight: item.weight,
      italic: item.italic,
    });
  }

  const unsupported: PdfUnsupportedItem[] = diagnostics.unsupported
    .filter((u) => u.construct !== 'hiddenRun')
    .map((u) => ({ construct: u.construct, pageIndex: u.pageIndex, detail: u.detail }));

  if (unencodable.length === 0 && unsupported.length === 0) {
    return { unencodable, unsupported, warning: null };
  }

  const MAX_NAMED = 10;
  const charList = unencodable
    .slice(0, MAX_NAMED)
    .map((u) => u.display)
    .join(', ');
  const restChars = unencodable.length - Math.min(unencodable.length, MAX_NAMED);
  const fullCharList = restChars > 0 ? `${charList} i ${restChars} innych` : charList;

  const uniquePolishConstructs = [...new Set(unsupported.map((u) => translateUnsupportedConstruct(u.construct)))].join(', ');

  const wholeParaNote =
    unencodableOnlyQuotes.length === 1
      ? `; dotyczy całego akapitu „${unencodableOnlyQuotes[0]}”`
      : unencodableOnlyQuotes.length >= 2
        ? `; dotyczy m.in. całych akapitów: „${unencodableOnlyQuotes[0]}”, „${unencodableOnlyQuotes[1]}”`
        : '';

  let warning: string;
  if (unencodable.length > 0 && unsupported.length === 0) {
    warning =
      unencodable.length === 1
        ? `Ostrzeżenie: czcionki PDF nie obsługują znaku ${fullCharList} (w PDF zostanie zastąpiony symbolem zastępczym${wholeParaNote}). Potwierdź zapis mimo to, aby utworzyć plik PDF.`
        : `Ostrzeżenie: czcionki PDF nie obsługują znaków: ${fullCharList} (w PDF zostaną zastąpione symbolem zastępczym${wholeParaNote}). Potwierdź zapis mimo to, aby utworzyć plik PDF.`;
  } else if (unencodable.length === 0) {
    warning = `Ostrzeżenie: eksport PDF nie obsługuje części elementów dokumentu (${uniquePolishConstructs}). Potwierdź zapis mimo to, aby utworzyć plik PDF.`;
  } else {
    const glyphPart = unencodable.length === 1 ? `znaku ${fullCharList}` : `znaków: ${fullCharList}`;
    const notePart = wholeParaNote ? ` (${wholeParaNote.slice(2)})` : '';
    warning = `Ostrzeżenie: czcionki PDF nie obsługują ${glyphPart}${notePart} oraz pominięto nieobsługiwane elementy (${uniquePolishConstructs}). Potwierdź zapis mimo to, aby utworzyć plik PDF.`;
  }

  return { unencodable, unsupported, warning };
}

// ---------------------------------------------------------------------------
// Combined verification pipeline
// ---------------------------------------------------------------------------

export async function verifyPdfExport(
  cleanDocxBytes: Uint8Array,
  pdfBytes: Uint8Array,
  diagnostics: PdfEngineDiagnostics,
  options: ExportPdfCoreOptions = {},
): Promise<PdfCoreResult> {
  if (
    pdfBytes.byteLength < 5 ||
    pdfBytes[0] !== 0x25 ||
    pdfBytes[1] !== 0x50 ||
    pdfBytes[2] !== 0x44 ||
    pdfBytes[3] !== 0x46 ||
    pdfBytes[4] !== 0x2d
  ) {
    return {
      ok: false,
      code: 'incomplete_text',
      reason: PDF_CORE_SENTENCES.unreadablePdf,
    };
  }

  let extracted;
  try {
    extracted = extractPdfPages(pdfBytes);
  } catch {
    return {
      ok: false,
      code: 'incomplete_text',
      reason: PDF_CORE_SENTENCES.unreadablePdf,
    };
  }

  const stories = await extractDocxStories(cleanDocxBytes, options.timestamp);
  const unencodableSet = new Set(diagnostics.unencodable.map((u) => u.codePoint));

  // Guard 1 (line-aligned consuming matching) + Guard 3 (overlap on Guard-1-classified lines)
  const { completeness, overlap, unencodableOnlyQuotes } = runLineAlignedGuards(
    extracted.pages,
    stories,
    unencodableSet,
  );

  if (!completeness.passed) {
    return {
      ok: false,
      code: 'incomplete_text',
      reason: completeness.reason!,
      missingParagraphCount: completeness.missingCount,
      missingParagraphQuotes: completeness.missingQuotes,
    };
  }

  // Guard 2: Unencodable / unsupported glyphs (with Polish construct descriptions and unencodable-only paragraph names)
  const glyph = buildGlyphWarning(diagnostics, unencodableOnlyQuotes);

  // Guard 4 (R-PDF-F): Fonts outside the bundled @stll/folio-fonts families (resolved through w:altName)
  const missingFonts = await detectMissingPdfFonts(cleanDocxBytes);
  const fontWarning = buildFontWarning(missingFonts);

  const warnings: string[] = [];
  if (glyph.warning) warnings.push(glyph.warning);
  if (overlap.warning) warnings.push(overlap.warning);
  if (fontWarning) warnings.push(fontWarning);

  if (warnings.length > 0) {
    const fingerprint = pdfWarningsFingerprint({
      unencodable: glyph.unencodable,
      unsupported: glyph.unsupported,
      overlapPages: overlap.overlapPages,
      hasHeaderOverlap: overlap.hasHeaderOverlap,
      hasFooterOverlap: overlap.hasFooterOverlap,
      missingFonts,
      warnings,
    });

    if (options.confirmWarningsFingerprint !== fingerprint) {
      const isStale = typeof options.confirmWarningsFingerprint === 'string' && options.confirmWarningsFingerprint.length > 0;
      const activeCategories =
        (glyph.warning ? 1 : 0) + (overlap.warning ? 1 : 0) + (fontWarning ? 1 : 0);
      const code = isStale
        ? 'stale_warning_confirmation'
        : activeCategories >= 2
          ? 'export_warnings'
          : glyph.warning
            ? 'glyph_warnings'
            : overlap.warning
              ? 'layout_warnings'
              : 'font_warnings';

      const reason = isStale
        ? PDF_CORE_SENTENCES.staleWarningsChanged
        : warnings.join(' ');

      return {
        ok: false,
        code,
        reason,
        warnings,
        ...(glyph.warning ? { glyphWarning: glyph.warning } : {}),
        ...(overlap.warning ? { layoutWarning: overlap.warning } : {}),
        ...(fontWarning ? { fontWarning } : {}),
        warningFingerprint: fingerprint,
        requiresGlyphConfirmation: glyph.warning !== null,
        requiresLayoutConfirmation: overlap.warning !== null,
        requiresFontConfirmation: fontWarning !== null,
        unencodable: glyph.unencodable,
        unsupported: glyph.unsupported,
        overlapPages: overlap.overlapPages,
        missingFonts,
      };
    }
  }

  return {
    ok: true,
    bytes: pdfBytes,
    pageCount: extracted.pageCount,
    warnings,
    unencodable: glyph.unencodable,
    unsupported: glyph.unsupported,
    overlapPages: overlap.overlapPages,
    missingFonts,
  };
}

// ---------------------------------------------------------------------------
// Folio-core exportDocxToPdf lazy engine wrapper
// ---------------------------------------------------------------------------

interface FolioPdfRuntime {
  exportDocxToPdf: typeof import('@stll/folio-core/export-pdf').exportDocxToPdf;
  fontSource: ReturnType<typeof import('@stll/folio-core/fonts/fontsourceFaces').createFontsourceFaces>['source'];
}

let runtimePromise: Promise<FolioPdfRuntime> | null = null;

function loadFolioPdfRuntime(): Promise<FolioPdfRuntime> {
  if (!runtimePromise) {
    runtimePromise = (async () => {
      const [{ exportDocxToPdf }, { createFontsourceFaces }, { folioFontFiles }] = await Promise.all([
        import('@stll/folio-core/export-pdf'),
        import('@stll/folio-core/fonts/fontsourceFaces'),
        import('@stll/folio-fonts/node'),
      ]);
      const faces = createFontsourceFaces(folioFontFiles);
      return { exportDocxToPdf, fontSource: faces.source };
    })();
  }
  return runtimePromise;
}

/**
 * Wraps the base `@stll/folio-fonts` `HeadlessFontSource` so that unknown document fonts resolve
 * through `word/fontTable.xml` (`w:altName`, `w:family`, `w:pitch`) to the exact bundled family
 * reported by `detectMissingPdfFonts` (e.g. `KancelariaCustomSans` with `w:altName="Calibri"`
 * loads `Carlito` instead of silently falling back to `Arimo`).
 */
function createDocumentFontSource(
  baseSource: FolioPdfRuntime['fontSource'],
  fontTable: ReadonlyMap<string, FontTableEntry>,
): FolioPdfRuntime['fontSource'] {
  if (fontTable.size === 0) return baseSource;
  return {
    load(request) {
      const resolved = resolveBundledReplacement(request.family, fontTable);
      if (resolved.covered) {
        const directBundled = DIRECTLY_COVERED_PDF_FONTS.get(request.family.trim().toLowerCase());
        if (directBundled) {
          const exact = baseSource.load({ ...request, family: directBundled });
          if (exact.length > 0) return exact;
        }
        return baseSource.load(request);
      }
      const substituted = baseSource.load({ ...request, family: resolved.substitutedWith });
      if (substituted.length > 0) return substituted;
      return baseSource.load(request);
    },
  };
}

export async function exportCleanDocxToPdf(
  cleanDocxBytes: Uint8Array,
  options: ExportPdfCoreOptions = {},
): Promise<PdfCoreResult> {
  try {
    const [runtime, fontTable] = await Promise.all([
      loadFolioPdfRuntime(),
      parseFontTableFromDocx(cleanDocxBytes),
    ]);
    const timestamp = options.timestamp ?? new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    const result = await runtime.exportDocxToPdf(cleanDocxBytes, {
      fonts: createDocumentFontSource(runtime.fontSource, fontTable),
      ...PDF_FIELD_CLOCK,
      timestamp,
    });
    if (result.isErr()) {
      return {
        ok: false,
        code: 'pdf_engine_failed',
        reason: PDF_CORE_SENTENCES.engineFailed,
      };
    }

    const v = result.value;
    return verifyPdfExport(
      cleanDocxBytes,
      v.bytes,
      {
        unencodable: v.unencodable,
        unsupported: v.unsupported,
      },
      { ...options, timestamp },
    );
  } catch {
    return {
      ok: false,
      code: 'pdf_engine_failed',
      reason: PDF_CORE_SENTENCES.engineFailed,
    };
  }
}
