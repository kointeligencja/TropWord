/**
 * OOXML font detection and `@stll/folio-fonts` substitution analysis for clean PDF export (R-PDF-F).
 *
 * Reads `word/fontTable.xml` (`w:altName`, `w:family`, `w:pitch`, embedded font refs),
 * `word/theme/theme1.xml` (or theme target from `word/_rels/document.xml.rels`),
 * `word/styles.xml` (`docDefaults`, default styles, and `w:basedOn` chains), and actual visible
 * text runs in `word/document.xml`, active headers/footers, footnotes, and endnotes.
 *
 * Compares fonts actually used on visible text against the text families bundled in `@stll/folio-fonts`
 * (and their direct metric-compatible equivalents), resolves `w:altName`, and reports which
 * requested font is replaced by which bundled family in the exported PDF.
 */
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import type { PdfMissingFont } from './types';

import { FOLIO_FONT_FAMILIES, FOLIO_FONT_PACKAGES, type FolioFontFamilyName } from '@stll/folio-fonts';

export type BundledFolioFontFamily = FolioFontFamilyName;

export const BUNDLED_FOLIO_FONT_FAMILIES = FOLIO_FONT_FAMILIES
  .filter(({ role }) => role === 'text')
  .map(({ family }) => {
    if (!isBundledFamily(family)) throw new Error('Missing PDF font package: ' + family);
    return family;
  });

function isBundledFamily(name: string): name is FolioFontFamilyName {
  return Object.hasOwn(FOLIO_FONT_PACKAGES, name);
}

// Symbol-only faces cover individual glyphs, not an entire requested text family.
export const DIRECTLY_COVERED_PDF_FONTS: ReadonlyMap<string, BundledFolioFontFamily> = new Map([
  ...BUNDLED_FOLIO_FONT_FAMILIES.map((family): [string, BundledFolioFontFamily] => [family.toLowerCase(), family]),
  // Arimo (Arial metric-compatible)
  ['arial', 'Arimo'],
  ['liberation sans', 'Arimo'],
  // Caladea (Cambria metric-compatible)
  ['cambria', 'Caladea'],
  // Carlito (Calibri metric-compatible)
  ['calibri', 'Carlito'],
  // Cousine (Courier New metric-compatible)
  ['courier new', 'Cousine'],
  ['liberation mono', 'Cousine'],
  // Lato (Aptos / Aptos Display substitute in folio-fonts)
  ['aptos', 'Lato'],
  ['aptos display', 'Lato'],
  // Noto Sans Arabic (Dubai & Arabic script)
  ['dubai', 'Noto Sans Arabic'],
  // Source Sans 3 (Segoe UI substitute in folio-fonts)
  ['segoe ui', 'Source Sans 3'],
  // Tinos (Times New Roman metric-compatible)
  ['times new roman', 'Tinos'],
  ['timesnewromanpsmt', 'Tinos'],
  ['liberation serif', 'Tinos'],
]);

/**
 * Known non-bundled fonts mapped to the bundled family that `@stll/folio-core` falls back to
 * (matching `FONT_MAPPINGS` / `FONT_MAPPING` in `@stll/folio-core`).
 */
const KNOWN_UNBUNDLED_FALLBACKS: ReadonlyMap<string, BundledFolioFontFamily> = new Map([
  // Serif -> Tinos
  ['georgia', 'Tinos'],
  ['garamond', 'Tinos'],
  ['palatino', 'Tinos'],
  ['palatino linotype', 'Tinos'],
  ['book antiqua', 'Tinos'],
  ['bookman old style', 'Tinos'],
  ['constantia', 'Tinos'],
  ['cg times', 'Tinos'],
  ['cambria math', 'Tinos'],
  ['times', 'Tinos'],
  ['david', 'Tinos'],
  ['frankruehl', 'Tinos'],
  ['simsun', 'Tinos'],
  ['ms mincho', 'Tinos'],
  ['batang', 'Tinos'],
  ['dejavu serif', 'Tinos'],
  // Sans-serif -> Arimo
  ['verdana', 'Montserrat'],
  ['tahoma', 'Arimo'],
  ['trebuchet ms', 'Arimo'],
  ['helvetica', 'Arimo'],
  ['arial narrow', 'Arimo'],
  ['century gothic', 'Arimo'],
  ['franklin gothic book', 'Arimo'],
  ['lucida sans', 'Arimo'],
  ['lucida sans unicode', 'Arimo'],
  ['impact', 'Arimo'],
  ['dejavu sans', 'Arimo'],
  ['roboto', 'Arimo'],
  ['open sans', 'Arimo'],
  ['inter', 'Arimo'],
  ['simhei', 'Arimo'],
  ['ms gothic', 'Arimo'],
  ['malgun gothic', 'Arimo'],
  // Sans-serif mapped to Carlito in folio-core's fontResolver
  ['calibri light', 'Carlito'],
  ['candara', 'Carlito'],
  ['corbel', 'Carlito'],
  // Monospace -> Cousine
  ['consolas', 'Cousine'],
  ['lucida console', 'Cousine'],
  ['courier', 'Cousine'],
  ['dejavu sans mono', 'Cousine'],
  ['menlo', 'Cousine'],
  ['monaco', 'Cousine'],
  // Arabic -> Noto Sans Arabic
  ['simplified arabic', 'Noto Sans Arabic'],
  ['sakkal majalla', 'Noto Sans Arabic'],
]);

export interface FontTableEntry {
  name: string;
  altName?: string;
  family?: string;
  pitch?: string;
  embedded: boolean;
}

export interface FontReplacementResolution {
  /** True when the font is directly covered by `@stll/folio-fonts` or embedded in the `.docx`. */
  covered: boolean;
  /** OOXML `<w:altName>` value from `word/fontTable.xml`, when declared. */
  altName?: string;
  /** The `@stll/folio-fonts` family (or embedded family) used in the PDF. */
  substitutedWith: string;
  /** True when `substitutedWith` was resolved through `w:altName`. */
  viaAltName: boolean;
}

interface RFontsAttrs {
  ascii?: string;
  hAnsi?: string;
  eastAsia?: string;
  cs?: string;
  asciiTheme?: string;
  hAnsiTheme?: string;
  eastAsiaTheme?: string;
  csTheme?: string;
}

interface ThemeFontSlot {
  latin?: string;
  ea?: string;
  cs?: string;
}

interface ThemeFontScheme {
  major: ThemeFontSlot;
  minor: ThemeFontSlot;
}

interface StyleFontEntry {
  styleId: string;
  type: string;
  isDefault: boolean;
  basedOn?: string;
  rFonts?: RFontsAttrs;
}

interface StylesFontMap {
  docDefaults?: RFontsAttrs;
  styles: Map<string, StyleFontEntry>;
  defaultParagraphStyleId?: string;
  defaultCharacterStyleId?: string;
}

type FontSlot = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';

function attrOf(attrs: Record<string, unknown>, localName: string): string | undefined {
  const raw =
    attrs[`w:${localName}`] ??
    attrs[`r:${localName}`] ??
    attrs[localName];
  if (typeof raw !== 'string') return undefined;
  const trimmed = raw.trim();
  return trimmed.length > 0 ? trimmed : undefined;
}

function readRFontsAttrs(attrs: Record<string, unknown>): RFontsAttrs {
  const out: RFontsAttrs = {};
  const ascii = attrOf(attrs, 'ascii');
  const hAnsi = attrOf(attrs, 'hAnsi');
  const eastAsia = attrOf(attrs, 'eastAsia');
  const cs = attrOf(attrs, 'cs');
  const asciiTheme = attrOf(attrs, 'asciiTheme');
  const hAnsiTheme = attrOf(attrs, 'hAnsiTheme');
  const eastAsiaTheme = attrOf(attrs, 'eastAsiaTheme');
  const csTheme = attrOf(attrs, 'cstheme') ?? attrOf(attrs, 'csTheme');
  if (ascii) out.ascii = ascii;
  if (hAnsi) out.hAnsi = hAnsi;
  if (eastAsia) out.eastAsia = eastAsia;
  if (cs) out.cs = cs;
  if (asciiTheme) out.asciiTheme = asciiTheme;
  if (hAnsiTheme) out.hAnsiTheme = hAnsiTheme;
  if (eastAsiaTheme) out.eastAsiaTheme = eastAsiaTheme;
  if (csTheme) out.csTheme = csTheme;
  return out;
}

function hasAnyRFonts(rf: RFontsAttrs): boolean {
  return Boolean(
    rf.ascii || rf.hAnsi || rf.eastAsia || rf.cs ||
    rf.asciiTheme || rf.hAnsiTheme || rf.eastAsiaTheme || rf.csTheme,
  );
}

function resolveThemeToken(token: string, theme: ThemeFontScheme | null): string | undefined {
  if (!theme) return undefined;
  const lower = token.trim().toLowerCase();
  const group = lower.startsWith('major') ? theme.major : lower.startsWith('minor') ? theme.minor : null;
  if (!group) return undefined;
  if (lower.includes('eastasia') || lower.includes('ea')) return group.ea ?? group.latin;
  if (lower.includes('bidi') || lower.includes('cs')) return group.cs ?? group.latin;
  return group.latin;
}

function resolveSlotFromRFonts(
  rf: RFontsAttrs | undefined,
  slot: FontSlot,
  theme: ThemeFontScheme | null,
): string | undefined {
  if (!rf) return undefined;
  if (slot === 'ascii') return rf.ascii ?? (rf.asciiTheme ? resolveThemeToken(rf.asciiTheme, theme) : undefined);
  if (slot === 'hAnsi') return rf.hAnsi ?? (rf.hAnsiTheme ? resolveThemeToken(rf.hAnsiTheme, theme) : undefined);
  if (slot === 'eastAsia') return rf.eastAsia ?? (rf.eastAsiaTheme ? resolveThemeToken(rf.eastAsiaTheme, theme) : undefined);
  return rf.cs ?? (rf.csTheme ? resolveThemeToken(rf.csTheme, theme) : undefined);
}

function parseRelsMap(relsXml: string): Map<string, { type: string; target: string }> {
  const map = new Map<string, { type: string; target: string }>();
  const parser = new SaxesParser({ xmlns: false });
  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local !== 'Relationship') return;
    const id = String(node.attributes.Id ?? '');
    const type = String(node.attributes.Type ?? '');
    const target = String(node.attributes.Target ?? '');
    const targetMode = String(node.attributes.TargetMode ?? '').toLowerCase();
    if (id && target && targetMode !== 'external') {
      map.set(id, { type, target });
    }
  });
  try {
    parser.write(relsXml).close();
  } catch {
    // ignore malformed rels
  }
  return map;
}

function normalizeWordTarget(target: string): string {
  const cleaned = target.replace(/^\/+/, '');
  if (cleaned.startsWith('word/')) return cleaned;
  return `word/${cleaned.replace(/^\.\//, '')}`;
}

export function parseFontTableXml(
  xml: string,
  validEmbeddedRelIds: ReadonlySet<string> = new Set(),
): Map<string, FontTableEntry> {
  const map = new Map<string, FontTableEntry>();
  const parser = new SaxesParser({ xmlns: false });
  let current: FontTableEntry | null = null;

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'font') {
      const name = attrOf(node.attributes, 'name');
      if (name) {
        current = { name, embedded: false };
      } else {
        current = null;
      }
      return;
    }
    if (!current) return;
    if (local === 'altName') {
      const alt = attrOf(node.attributes, 'val');
      if (alt && alt.toLowerCase() !== current.name.toLowerCase()) {
        current.altName = alt;
      }
    } else if (local === 'family') {
      const fam = attrOf(node.attributes, 'val');
      if (fam) current.family = fam.toLowerCase();
    } else if (local === 'pitch') {
      const pitch = attrOf(node.attributes, 'val');
      if (pitch) current.pitch = pitch.toLowerCase();
    } else if (
      local === 'embedRegular' ||
      local === 'embedBold' ||
      local === 'embedItalic' ||
      local === 'embedBoldItalic'
    ) {
      const rId = attrOf(node.attributes, 'id');
      if (rId && validEmbeddedRelIds.has(rId)) {
        current.embedded = true;
      }
    }
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'font' && current) {
      const key = current.name.toLowerCase();
      if (!map.has(key)) map.set(key, current);
      current = null;
    }
  });

  try {
    parser.write(xml).close();
  } catch {
    // ignore malformed fontTable
  }
  return map;
}

export function parseThemeFontSchemeXml(xml: string): ThemeFontScheme {
  const scheme: ThemeFontScheme = { major: {}, minor: {} };
  const parser = new SaxesParser({ xmlns: false });
  let bucket: 'major' | 'minor' | null = null;

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'majorFont') {
      bucket = 'major';
      return;
    }
    if (local === 'minorFont') {
      bucket = 'minor';
      return;
    }
    if (!bucket) return;
    const typeface = attrOf(node.attributes, 'typeface');
    if (!typeface) return;
    if (local === 'latin' && !scheme[bucket].latin) scheme[bucket].latin = typeface;
    else if (local === 'ea' && !scheme[bucket].ea) scheme[bucket].ea = typeface;
    else if (local === 'cs' && !scheme[bucket].cs) scheme[bucket].cs = typeface;
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'majorFont' || local === 'minorFont') {
      bucket = null;
    }
  });

  try {
    parser.write(xml).close();
  } catch {
    // ignore malformed theme
  }
  return scheme;
}

export function parseStylesFontsXml(xml: string): StylesFontMap {
  const result: StylesFontMap = { styles: new Map() };
  const parser = new SaxesParser({ xmlns: false });
  let inDocDefaults = false;
  let inRPrDefault = false;
  let curStyle: StyleFontEntry | null = null;
  let inRPr = false;

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'docDefaults') {
      inDocDefaults = true;
      return;
    }
    if (inDocDefaults && local === 'rPrDefault') {
      inRPrDefault = true;
      return;
    }
    if (local === 'style') {
      const styleId = attrOf(node.attributes, 'styleId');
      const type = (attrOf(node.attributes, 'type') ?? '').toLowerCase();
      const defRaw = (attrOf(node.attributes, 'default') ?? '').toLowerCase();
      const isDefault = defRaw === '1' || defRaw === 'true';
      if (styleId) {
        curStyle = { styleId, type, isDefault };
        result.styles.set(styleId, curStyle);
        if (isDefault && type === 'paragraph' && !result.defaultParagraphStyleId) {
          result.defaultParagraphStyleId = styleId;
        } else if (isDefault && type === 'character' && !result.defaultCharacterStyleId) {
          result.defaultCharacterStyleId = styleId;
        }
      } else {
        curStyle = null;
      }
      return;
    }
    if (curStyle && local === 'basedOn') {
      const basedOn = attrOf(node.attributes, 'val');
      if (basedOn) curStyle.basedOn = basedOn;
      return;
    }
    if (local === 'rPr') {
      inRPr = true;
      return;
    }
    if (local === 'rFonts' && inRPr) {
      const rf = readRFontsAttrs(node.attributes);
      if (!hasAnyRFonts(rf)) return;
      if (inRPrDefault) {
        result.docDefaults = { ...result.docDefaults, ...rf };
      } else if (curStyle) {
        curStyle.rFonts = { ...curStyle.rFonts, ...rf };
      }
    }
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop();
    if (local === 'docDefaults') {
      inDocDefaults = false;
      inRPrDefault = false;
    } else if (local === 'rPrDefault') {
      inRPrDefault = false;
    } else if (local === 'style') {
      curStyle = null;
    } else if (local === 'rPr') {
      inRPr = false;
    }
  });

  try {
    parser.write(xml).close();
  } catch {
    // ignore malformed styles
  }
  return result;
}

function detectCategoryBundledFallback(
  fontName: string,
  entry?: FontTableEntry,
): BundledFolioFontFamily {
  const lower = fontName.trim().toLowerCase();
  const direct = DIRECTLY_COVERED_PDF_FONTS.get(lower);
  if (direct) return direct;
  const known = KNOWN_UNBUNDLED_FALLBACKS.get(lower);
  if (known) return known;

  if (entry?.pitch === 'fixed' || entry?.family === 'modern') return 'Cousine';
  if (entry?.family === 'roman') return 'Tinos';
  if (entry?.family === 'swiss') return 'Arimo';

  if (
    lower.includes('mono') ||
    lower.includes('courier') ||
    lower.includes('consolas') ||
    lower.includes('console') ||
    lower.includes('code') ||
    lower.includes('terminal')
  ) {
    return 'Cousine';
  }
  if (
    lower.includes('times') ||
    lower.includes('georgia') ||
    lower.includes('garamond') ||
    lower.includes('palatino') ||
    lower.includes('baskerville') ||
    lower.includes('bodoni') ||
    lower.includes('cambria') ||
    lower.includes('mincho') ||
    lower.includes('明朝') ||
    lower.includes('明體') ||
    lower.includes('宋') ||
    lower.includes('ming') ||
    lower.includes('song') ||
    lower.includes('serif')
  ) {
    return 'Tinos';
  }
  return 'Arimo';
}

export function resolveBundledReplacement(
  requested: string,
  fontTable: ReadonlyMap<string, FontTableEntry>,
): FontReplacementResolution {
  const trimmed = requested.trim();
  const lower = trimmed.toLowerCase();
  const entry = fontTable.get(lower);

  if (entry?.embedded) {
    return {
      covered: true,
      substitutedWith: trimmed,
      viaAltName: false,
    };
  }

  const direct = DIRECTLY_COVERED_PDF_FONTS.get(lower);
  if (direct) {
    return {
      covered: true,
      substitutedWith: direct,
      viaAltName: false,
    };
  }

  // Walk w:altName chain (with cycle protection) to find what bundled family it maps to.
  const firstAltName = entry?.altName;
  if (firstAltName) {
    const visited = new Set<string>([lower]);
    let cur = firstAltName;
    for (let depth = 0; depth < 4; depth += 1) {
      const curLower = cur.trim().toLowerCase();
      if (!curLower || visited.has(curLower)) break;
      visited.add(curLower);

      const altDirect = DIRECTLY_COVERED_PDF_FONTS.get(curLower);
      if (altDirect) {
        return {
          covered: false,
          altName: firstAltName,
          substitutedWith: altDirect,
          viaAltName: true,
        };
      }
      const altKnown = KNOWN_UNBUNDLED_FALLBACKS.get(curLower);
      if (altKnown) {
        return {
          covered: false,
          altName: firstAltName,
          substitutedWith: altKnown,
          viaAltName: true,
        };
      }
      const nextEntry = fontTable.get(curLower);
      if (nextEntry?.altName) {
        cur = nextEntry.altName;
        continue;
      }
      return {
        covered: false,
        altName: firstAltName,
        substitutedWith: detectCategoryBundledFallback(cur, nextEntry ?? entry),
        viaAltName: true,
      };
    }
  }

  return {
    covered: false,
    ...(firstAltName ? { altName: firstAltName } : {}),
    substitutedWith: detectCategoryBundledFallback(trimmed, entry),
    viaAltName: false,
  };
}

function classifyTextScripts(text: string): {
  ascii: boolean;
  hAnsi: boolean;
  eastAsia: boolean;
  cs: boolean;
} {
  let ascii = false;
  let hAnsi = false;
  let eastAsia = false;
  let cs = false;

  for (const ch of text) {
    const cp = ch.codePointAt(0);
    if (cp === undefined) continue;
    // Skip whitespace / control characters so space-only runs do not claim fonts.
    if (cp <= 0x20 || cp === 0x00a0 || cp === 0xfeff) continue;
    if (cp <= 0x7f) {
      ascii = true;
    } else if (
      (cp >= 0x0590 && cp <= 0x077f) || // Hebrew, Arabic, Syriac
      (cp >= 0x0780 && cp <= 0x07bf) || // Thaana
      (cp >= 0x0900 && cp <= 0x0e7f) || // Indic / Thai
      (cp >= 0xfb50 && cp <= 0xfdff) || // Arabic Presentation Forms-A
      (cp >= 0xfe70 && cp <= 0xfeff)    // Arabic Presentation Forms-B
    ) {
      cs = true;
    } else if (
      (cp >= 0x2e80 && cp <= 0x9fff) ||
      (cp >= 0xac00 && cp <= 0xd7af) ||
      (cp >= 0xf900 && cp <= 0xfaff) ||
      (cp >= 0xff00 && cp <= 0xffef)
    ) {
      eastAsia = true;
    } else {
      // Latin-1 Supplement (§), Latin Extended-A/B (Polish ąćęłńóśźż), punctuation, etc.
      hAnsi = true;
    }
  }
  return { ascii, hAnsi, eastAsia, cs };
}

function resolveStyleChainSlot(
  styleId: string | undefined,
  slot: FontSlot,
  styles: StylesFontMap,
  theme: ThemeFontScheme | null,
): string | undefined {
  let curId = styleId;
  const visited = new Set<string>();
  while (curId && !visited.has(curId)) {
    visited.add(curId);
    const entry = styles.styles.get(curId);
    if (!entry) break;
    const direct = resolveSlotFromRFonts(entry.rFonts, slot, theme);
    if (direct) return direct;
    curId = entry.basedOn;
  }
  return undefined;
}

function resolveEffectiveRunFont(
  slot: FontSlot,
  runRFonts: RFontsAttrs | undefined,
  rStyleId: string | undefined,
  pStyleId: string | undefined,
  styles: StylesFontMap,
  theme: ThemeFontScheme | null,
): string {
  const fromRun = resolveSlotFromRFonts(runRFonts, slot, theme);
  if (fromRun) return fromRun;

  if (rStyleId) {
    const fromCharStyle = resolveStyleChainSlot(rStyleId, slot, styles, theme);
    if (fromCharStyle) return fromCharStyle;
  }

  const effectivePStyle = pStyleId ?? styles.defaultParagraphStyleId;
  if (effectivePStyle) {
    const fromParaStyle = resolveStyleChainSlot(effectivePStyle, slot, styles, theme);
    if (fromParaStyle) return fromParaStyle;
  }

  const fromDefaults = resolveSlotFromRFonts(styles.docDefaults, slot, theme);
  if (fromDefaults) return fromDefaults;

  // For hAnsi without an explicit hAnsi slot, OOXML/Word falls back to the ascii slot before Times New Roman.
  if (slot === 'hAnsi') {
    return resolveEffectiveRunFont('ascii', runRFonts, rStyleId, pStyleId, styles, theme);
  }
  return 'Times New Roman';
}

function collectUsedFontsFromStoryXml(
  xml: string,
  sourceLabel: string,
  styles: StylesFontMap,
  theme: ThemeFontScheme | null,
  usedByLower: Map<string, { name: string; sources: Set<string> }>,
): void {
  const parser = new SaxesParser({ xmlns: false });
  const SKIP_SUBTREES = new Set([
    'del',
    'moveFrom',
    'instrText',
    'delInstrText',
    'delText',
    'pPrChange',
    'rPrChange',
    'sectPrChange',
    'tblPrChange',
    'trPrChange',
    'tcPrChange',
    'fallback',
    'oMath',
    'oMathPara',
  ]);

  let skipDepth = 0;
  let skipNoteSeparator = false;
  const pStyleStack: Array<string | undefined> = [];
  let inPPr = false;
  let inRun = false;
  let inRPr = false;
  let inText = false;
  let runHidden = false;
  let runRStyle: string | undefined;
  let runRFonts: RFontsAttrs | undefined;
  let runText = '';
  const fieldPhaseStack: Array<'instr' | 'result'> = [];

  const inFieldInstr = (): boolean => fieldPhaseStack.some((phase) => phase === 'instr');

  const recordFont = (fontName: string) => {
    const trimmed = fontName.trim();
    if (!trimmed) return;
    const key = trimmed.toLowerCase();
    let rec = usedByLower.get(key);
    if (!rec) {
      rec = { name: trimmed, sources: new Set<string>() };
      usedByLower.set(key, rec);
    }
    rec.sources.add(sourceLabel);
  };

  parser.on('opentag', (node) => {
    const local = node.name.split(':').pop() ?? node.name;
    if (skipDepth > 0) {
      skipDepth += 1;
      return;
    }
    if (local === 'footnote' || local === 'endnote') {
      const noteType = (attrOf(node.attributes, 'type') ?? '').toLowerCase();
      if (noteType === 'separator' || noteType === 'continuationseparator' || noteType === 'continuationnotice') {
        skipNoteSeparator = true;
        skipDepth = 1;
        return;
      }
      skipNoteSeparator = false;
      return;
    }
    if (SKIP_SUBTREES.has(local)) {
      skipDepth = 1;
      return;
    }
    if (local === 'p') {
      pStyleStack.push(undefined);
      return;
    }
    if (local === 'pPr' && !inRun) {
      inPPr = true;
      return;
    }
    if (inPPr && !inRun && local === 'pStyle') {
      const val = attrOf(node.attributes, 'val');
      if (val && pStyleStack.length > 0) {
        pStyleStack[pStyleStack.length - 1] = val;
      }
      return;
    }
    if (local === 'r') {
      inRun = true;
      inRPr = false;
      runHidden = false;
      runRStyle = undefined;
      runRFonts = undefined;
      runText = '';
      return;
    }
    if (!inRun) return;
    if (local === 'rPr') {
      inRPr = true;
      return;
    }
    if (inRPr) {
      if (local === 'rStyle') {
        runRStyle = attrOf(node.attributes, 'val');
      } else if (local === 'rFonts') {
        const rf = readRFontsAttrs(node.attributes);
        if (hasAnyRFonts(rf)) runRFonts = { ...runRFonts, ...rf };
      } else if (local === 'vanish' || local === 'webHidden' || local === 'specVanish') {
        const val = (attrOf(node.attributes, 'val') ?? '1').toLowerCase();
        if (val !== '0' && val !== 'false') runHidden = true;
      }
      return;
    }
    if (local === 'fldChar') {
      const t = (attrOf(node.attributes, 'fldCharType') ?? '').toLowerCase();
      if (t === 'begin') fieldPhaseStack.push('instr');
      else if (t === 'separate' && fieldPhaseStack.length > 0) {
        fieldPhaseStack[fieldPhaseStack.length - 1] = 'result';
      } else if (t === 'end') {
        fieldPhaseStack.pop();
      }
      return;
    }
    if (local === 't' && !runHidden) {
      inText = true;
    }
  });

  parser.on('text', (text) => {
    if (skipDepth > 0 || skipNoteSeparator || !inText || runHidden || inFieldInstr()) return;
    runText += text;
  });

  parser.on('closetag', (node) => {
    const local = node.name.split(':').pop() ?? node.name;
    if (skipDepth > 0) {
      skipDepth -= 1;
      if (skipDepth === 0) skipNoteSeparator = false;
      return;
    }
    if (local === 'pPr' && !inRun) {
      inPPr = false;
    } else if (local === 'rPr') {
      inRPr = false;
    } else if (local === 't') {
      inText = false;
    } else if (local === 'r') {
      if (!runHidden && runText.length > 0) {
        const scripts = classifyTextScripts(runText);
        const pStyleId = pStyleStack.at(-1);
        if (scripts.ascii) {
          recordFont(resolveEffectiveRunFont('ascii', runRFonts, runRStyle, pStyleId, styles, theme));
        }
        if (scripts.hAnsi) {
          recordFont(resolveEffectiveRunFont('hAnsi', runRFonts, runRStyle, pStyleId, styles, theme));
        }
        if (scripts.eastAsia) {
          recordFont(resolveEffectiveRunFont('eastAsia', runRFonts, runRStyle, pStyleId, styles, theme));
        }
        if (scripts.cs) {
          recordFont(resolveEffectiveRunFont('cs', runRFonts, runRStyle, pStyleId, styles, theme));
        }
      }
      inRun = false;
      inRPr = false;
      inText = false;
      runHidden = false;
      runText = '';
    } else if (local === 'p') {
      pStyleStack.pop();
    }
  });

  try {
    parser.write(xml).close();
  } catch {
    // ignore malformed XML
  }
}

export async function parseFontTableFromDocx(
  docxBytes: Uint8Array,
): Promise<Map<string, FontTableEntry>> {
  try {
    const zip = await JSZip.loadAsync(docxBytes);
    const ftEntry = zip.file('word/fontTable.xml');
    if (!ftEntry) return new Map();

    const validEmbeddedRelIds = new Set<string>();
    const ftRelsEntry = zip.file('word/_rels/fontTable.xml.rels');
    if (ftRelsEntry) {
      const rels = parseRelsMap(await ftRelsEntry.async('string'));
      for (const [rId, rel] of rels) {
        const targetPath = normalizeWordTarget(rel.target);
        if (zip.file(targetPath)) {
          validEmbeddedRelIds.add(rId);
        }
      }
    }
    return parseFontTableXml(await ftEntry.async('string'), validEmbeddedRelIds);
  } catch {
    return new Map();
  }
}

/**
 * Inspects a `.docx` package and returns all fonts actually used on visible text that are not
 * among the bundled `@stll/folio-fonts` families (or their metric-compatible equivalents),
 * resolved through `word/fontTable.xml` (`w:altName`), `word/styles.xml`, and `word/theme/theme1.xml`.
 */
export async function detectMissingPdfFonts(docxBytes: Uint8Array): Promise<PdfMissingFont[]> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(docxBytes);
  } catch {
    return [];
  }

  const docEntry = zip.file('word/document.xml');
  if (!docEntry) return [];

  const relsEntry = zip.file('word/_rels/document.xml.rels');
  const docRels = relsEntry ? parseRelsMap(await relsEntry.async('string')) : new Map<string, { type: string; target: string }>();

  // 1. Parse word/fontTable.xml (+ embedded font rels)
  const validEmbeddedRelIds = new Set<string>();
  const ftRelsEntry = zip.file('word/_rels/fontTable.xml.rels');
  if (ftRelsEntry) {
    const ftRels = parseRelsMap(await ftRelsEntry.async('string'));
    for (const [rId, rel] of ftRels) {
      if (zip.file(normalizeWordTarget(rel.target))) {
        validEmbeddedRelIds.add(rId);
      }
    }
  }
  const ftEntry = zip.file('word/fontTable.xml');
  const fontTable = ftEntry
    ? parseFontTableXml(await ftEntry.async('string'), validEmbeddedRelIds)
    : new Map<string, FontTableEntry>();

  // 2. Parse theme font scheme (via rels or default word/theme/theme1.xml)
  let themePath = 'word/theme/theme1.xml';
  for (const rel of docRels.values()) {
    if (rel.type.endsWith('/theme')) {
      themePath = normalizeWordTarget(rel.target);
      break;
    }
  }
  const themeEntry = zip.file(themePath);
  const theme = themeEntry ? parseThemeFontSchemeXml(await themeEntry.async('string')) : null;

  // 3. Parse word/styles.xml
  const stylesEntry = zip.file('word/styles.xml');
  const styles: StylesFontMap = stylesEntry
    ? parseStylesFontsXml(await stylesEntry.async('string'))
    : { styles: new Map() };

  // 4. Collect fonts actually used on visible text runs across body, headers, footers, footnotes, endnotes
  const usedByLower = new Map<string, { name: string; sources: Set<string> }>();
  const docXml = await docEntry.async('string');
  collectUsedFontsFromStoryXml(docXml, 'document', styles, theme, usedByLower);

  // Collect referenced headers & footers (avoiding orphaned parts)
  const referencedHfTargets = new Set<string>();
  for (const m of docXml.matchAll(/<w:(?:header|footer)Reference\b[^>]*r:id="([^"]+)"/g)) {
    const rel = docRels.get(m[1]);
    if (rel) referencedHfTargets.add(normalizeWordTarget(rel.target));
  }
  for (const target of [...referencedHfTargets].sort()) {
    const part = zip.file(target);
    if (!part) continue;
    const sourceLabel = target.includes('footer') ? 'footer' : 'header';
    collectUsedFontsFromStoryXml(await part.async('string'), sourceLabel, styles, theme, usedByLower);
  }

  for (const [partPath, label] of [
    ['word/footnotes.xml', 'footnote'],
    ['word/endnotes.xml', 'endnote'],
  ] as const) {
    const part = zip.file(partPath);
    if (!part) continue;
    collectUsedFontsFromStoryXml(await part.async('string'), label, styles, theme, usedByLower);
  }

  // 5. Compare against bundled @stll/folio-fonts families and resolve w:altName
  const missing: PdfMissingFont[] = [];
  for (const rec of usedByLower.values()) {
    const res = resolveBundledReplacement(rec.name, fontTable);
    if (res.covered) continue;
    missing.push({
      requested: rec.name,
      ...(res.altName ? { altName: res.altName } : {}),
      substitutedWith: res.substitutedWith,
      sources: [...rec.sources].sort(),
    });
  }

  missing.sort((a, b) => a.requested.localeCompare(b.requested, 'pl'));
  return missing;
}

export function formatMissingFontMapping(item: PdfMissingFont): string {
  if (item.altName) {
    return `„${item.requested}” → ${item.substitutedWith} (wg altName: ${item.altName})`;
  }
  return `„${item.requested}” → ${item.substitutedWith}`;
}

/**
 * Guard 4: Builds a clear Polish warning for PDF export when the document uses fonts outside
 * the bundled `@stll/folio-fonts` families. Export remains allowed after explicit confirmation.
 */
export function buildFontWarning(missingFonts: readonly PdfMissingFont[]): string | null {
  if (missingFonts.length === 0) return null;

  const MAX_NAMED = 8;
  const listed = missingFonts
    .slice(0, MAX_NAMED)
    .map(formatMissingFontMapping)
    .join(', ');
  const rest = missingFonts.length - Math.min(missingFonts.length, MAX_NAMED);
  const fullList = rest > 0 ? `${listed} i ${rest} innych` : listed;

  const noun = missingFonts.length === 1 ? 'czcionki' : 'czcionek';
  return `Ostrzeżenie: dokument używa ${noun} spoza zestawu PDF: ${fullList} — inne szerokości znaków mogą zmienić podział stron i układ podpisów. Potwierdź zapis mimo to, aby utworzyć plik PDF.`;
}
