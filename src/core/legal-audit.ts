import { isPolishText } from './document-language';
import type {
  AuditCheckType,
  CitationKind,
  CitationVerification,
  CrossRefAuditSummary,
  DocumentBlock,
  DocumentModel,
  LegalAuditFinding,
  LegalAuditOptions,
  LegalAuditReport,
  LegalAuditRuleId,
  ParagraphBlock,
  TextSegment,
  TypographyScope,
  WorkMode,
} from './types';

/**
 * Canonical rule for whether an audit finding deserves a lawyer's attention (`Błąd` or `Do oceny`).
 * Excludes advisory `info` findings, unverified pre-existing body citations, and Word auto-numbering notes.
 */
export function isActionableAuditFinding(finding: LegalAuditFinding): boolean {
  return finding.severity === 'error' || finding.severity === 'warning';
}

function fnv1aHex(input: string, seed: number): string {
  let hash = seed >>> 0;
  for (let i = 0; i < input.length; i += 1) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash.toString(16).padStart(8, '0');
}

/** Deterministic, pure, browser-safe content fingerprint (16 hex chars) for audit findings. */
export function computeAuditFindingFingerprint(finding: Pick<LegalAuditFinding, 'ruleId' | 'category' | 'stableId' | 'anchorId' | 'title' | 'excerpt'>): string {
  const canonical = [
    finding.ruleId ?? finding.category,
    finding.stableId ?? finding.anchorId,
    finding.title.replace(/\s+/g, ' ').trim(),
    finding.excerpt.replace(/\s+/g, ' ').trim().slice(0, 80),
  ].join('|');
  return `${fnv1aHex(canonical, 0x811c9dc5)}${fnv1aHex(canonical, 0x9e3779b1)}`;
}

/**
 * Pluggable hook for v2 Trop MCP server (`verify_citations`).
 */
export interface LegalVerifier {
  verifyCitations(citations: string[]): Promise<CitationVerification[]>;
}

const COURT_SIGNATURE_SOURCE =
  '[IVX]{1,4}\\s+(?:CSK|CNPP|CZP|ACa|ACz|PK|UK|KK|K|C|GC|AGa|FPS|OPS|NPS|GPS|FPK|OPK|FSK|OSK|GSK|FZ|OZ|GZ|FW|OW|GW|SAB\\/[A-Z][a-z]{1,3}|SA\\/[A-Z][a-z]{1,3}|SA)\\s+\\d+\\/\\d{2,4}';

export function classifyCitationKind(citationText: string): CitationKind {
  if (/\b(?:Rozporządzeni[aeu]\s*\(?(?:UE|WE)|Dyrektyw|TSUE|EUR-Lex|RODO|GDPR)/i.test(citationText)) {
    return 'eu';
  }
  if (/\b(?:interpretacj|DKIS|KIS|011\d-KD)/i.test(citationText)) {
    return 'interpretation';
  }
  if (
    new RegExp(`\\b(?:sygn\\.?\\s*akt|${COURT_SIGNATURE_SOURCE})`, 'u').test(citationText)
  ) {
    return 'ruling';
  }
  return 'act';
}

/**
 * Trop rule: no verification yet is represented by an EMPTY `checks` array (NOT an "unverified" status).
 */
export function buildInitialVerifications(citations: string[]): CitationVerification[] {
  const unique = Array.from(new Set(citations.map((c) => c.trim()).filter(Boolean)));
  return unique.map((text) => ({
    citation: {
      kind: classifyCitationKind(text),
      text,
    },
    checks: [],
    words: '',
  }));
}

export function normalizeCitationVerifications(verifications: CitationVerification[]): CitationVerification[] {
  return verifications.map((verification) => ({
    ...verification,
    checks: Array.isArray(verification.checks) ? verification.checks.map((check) => {
      const status: string | undefined = check?.status;
      if (status === 'checked-found') return { ...check, status: 'checked_found' } as typeof check;
      if (status === 'not-found') return { ...check, status: 'not_found' } as typeof check;
      return check;
    }) : [],
  }));
}

/** Lawyer-facing rule. The MCP tool description must include this sentence verbatim. */
export const verificationFlagDescription =
  'Flaga „do sprawdzenia” znika tylko wtedy, gdy lista checks ma długość większą od 0 i każde sprawdzenie ma stan dodatni swojego rodzaju: register → found, quotation → checked_found, in_force → in_force. Inny stan, brak stanu albo nieznany rodzaj zostawia flagę. Pole words jest pokazywane dosłownie.';

const positiveVerificationStatus: Record<string, string> = {
  register: 'found',
  quotation: 'checked_found',
  in_force: 'in_force',
};

export function isVerificationOpen(v: CitationVerification): boolean {
  if (!v || !Array.isArray(v.checks) || v.checks.length === 0) return true;
  return !v.checks.every((c) => {
    const kind = c?.check;
    const positive = typeof kind === 'string' && Object.hasOwn(positiveVerificationStatus, kind)
      ? positiveVerificationStatus[kind]
      : undefined;
    return positive !== undefined && c?.status === positive;
  });
}

export function citationLookupKey(text: string): string {
  return text.replace(/\s+/g, ' ').trim().toLowerCase();
}

export function hasOpenVerificationFlag(verifications?: CitationVerification[]): boolean {
  return verifications?.some(isVerificationOpen) ?? false;
}

export function formatVerificationDisplay(v: CitationVerification): string {
  const words = typeof v.words === 'string' ? v.words : '';
  if (!Array.isArray(v.checks) || v.checks.length === 0) {
    return words.length > 0
      ? `do sprawdzenia: nic nie sprawdzono\n${words}`
      : 'do sprawdzenia: nic nie sprawdzono';
  }
  if (words.length > 0) return words;
  return v.checks.map((c) => {
    if (c?.check === 'register') return `${c.registry}: ${c.status}${c.reason ? ` (${c.reason})` : ''}`;
    if (c?.check === 'quotation') return `cytat: ${c.status}`;
    if (c?.check === 'in_force') return `obowiązywanie: ${c.status}`;
    return 'Nierozpoznany rodzaj sprawdzenia.';
  }).join(' · ');
}

interface FlatParagraphEntry {
  anchorId: string;
  stableId?: string;
  locationLabel: string;
  text: string;
  ownRanges: Array<[number, number]>;
  paragraph: ParagraphBlock;
  /** Set only for paragraphs inside a table cell (row-major order, same as `flattenParagraphs`). */
  table?: { tableId: string; row: number; col: number };
}

const SPACING_INLINE_ELEMENT_RE = /^w:(?:tab|br|cr|footnoteReference|endnoteReference)$/;

function isOwnAuthor(author: string | undefined, ownAuthors: ReadonlySet<string>): boolean {
  if (!author) return true;
  return ownAuthors.has(author);
}

/**
 * Visible paragraph text plus character ranges owned by `ownAuthors` insertions.
 * Opaque inline elements that visually separate words (tab, line break, footnote/endnote marks)
 * carry no text of their own, so a single space is inserted when they would otherwise glue two words.
 */
function getVisibleTextWithOwnRanges(
  paragraph: ParagraphBlock,
  ownAuthors: ReadonlySet<string>,
): { text: string; ownRanges: Array<[number, number]> } {
  const parts: string[] = [];
  const ownRanges: Array<[number, number]> = [];
  let offset = 0;
  let pendingSeparator = false;
  const wholeParagraphOwn =
    Boolean(paragraph.isNewTrackedParagraph) && isOwnAuthor(paragraph.trackedAuthor, ownAuthors);

  for (const segment of paragraph.segments) {
    if (segment.type === 'del' || segment.hidden) continue;
    if (!segment.text) {
      if (segment.inlineElementName && SPACING_INLINE_ELEMENT_RE.test(segment.inlineElementName)) {
        pendingSeparator = true;
      }
      continue;
    }
    if (pendingSeparator) {
      const previous = parts.length ? parts[parts.length - 1] : '';
      if (previous && !/\s$/u.test(previous) && !/^[\s.,;:!?)\]”"»]/u.test(segment.text)) {
        parts.push(' ');
        offset += 1;
      }
      pendingSeparator = false;
    }
    const segStart = offset;
    parts.push(segment.text);
    offset += segment.text.length;
    if (wholeParagraphOwn || (segment.type === 'ins' && isOwnAuthor(segment.author, ownAuthors))) {
      const prev = ownRanges[ownRanges.length - 1];
      if (prev && prev[1] === segStart) {
        prev[1] = offset;
      } else {
        ownRanges.push([segStart, offset]);
      }
    }
  }
  return { text: parts.join(''), ownRanges };
}

function isOffsetInOwnRanges(offset: number, length: number, ownRanges: ReadonlyArray<[number, number]>): boolean {
  if (ownRanges.length === 0) return false;
  const end = offset + Math.max(1, length);
  return ownRanges.some(([from, to]) => offset < to && end > from);
}

function isCitationInOwnRanges(text: string, citation: string, ownRanges: ReadonlyArray<[number, number]>): boolean {
  if (ownRanges.length === 0) return false;
  const needle = citationLookupKey(citation);
  if (!needle) return false;
  for (const [from, to] of ownRanges) {
    const slice = text.slice(from, to);
    if (citationLookupKey(slice).includes(needle)) return true;
  }
  // Fallback: check if citation spans a boundary overlapping an own insertion range
  const rawIdx = text.toLowerCase().indexOf(citation.toLowerCase());
  if (rawIdx >= 0 && isOffsetInOwnRanges(rawIdx, citation.length, ownRanges)) return true;
  return false;
}

function flattenParagraphs(blocks: DocumentBlock[], ownAuthors: ReadonlySet<string>): FlatParagraphEntry[] {
  const list: FlatParagraphEntry[] = [];
  for (const block of blocks) {
    if (block.kind === 'paragraph') {
      const { text, ownRanges } = getVisibleTextWithOwnRanges(block, ownAuthors);
      const sec = text.match(/^(§\s*\d+[a-z]?|Załącznik\s+nr\s+\d+)/i);
      list.push({
        anchorId: block.anchorId,
        stableId: block.stableId,
        locationLabel: sec ? `${sec[1]} (${block.anchorId})` : block.anchorId,
        text,
        ownRanges,
        paragraph: block,
      });
    } else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const para of cell.paragraphs) {
            const { text, ownRanges } = getVisibleTextWithOwnRanges(para, ownAuthors);
            list.push({
              anchorId: para.anchorId,
              stableId: para.stableId,
              locationLabel: `Tabela ${block.tableId.replace('tbl_', '')}, w.${row.rowIndex + 1} kol.${cell.colIndex + 1}`,
              text,
              ownRanges,
              paragraph: para,
              table: { tableId: block.tableId, row: row.rowIndex, col: cell.colIndex },
            });
          }
        }
      }
    }
  }
  return list;
}

const LEGAL_CITATION_PATTERNS: RegExp[] = [
  /\bart\.?\s*\d+[a-z]?(?:\s*§\s*\d+[a-z]?)?(?:\s*ust\.?\s*\d+)?(?:\s*pkt\s*\d+)?(?:\s*lit\.?\s*[a-z]\)?)?\s+(?:k\.c\.|k\.p\.c\.|k\.s\.h\.|k\.p\.|k\.k\.|k\.p\.a\.|p\.z\.p\.|u\.p\.a\.p\.p\.|RODO|Kodeksu\s+(?:postępowania\s+(?:cywilnego|karnego|administracyjnego)|spółek\s+handlowych|karnego\s+(?:skarbowego|wykonawczego)|rodzinnego\s+i\s+opiekuńczego|cywilnego|karnego|pracy|wykroczeń|wyborczego|morskiego))/giu,
  /\b(?:motyw|motywu)\s+\d+\s+RODO/giu,
  /\bustaw[aąey]\s+z\s+dnia\s+\d{1,2}\s+\p{L}+\s+\d{4}\s*r\.?(?:\s+o(?:\s+[\p{L}-]+){1,10})?/giu,
  /\bDz\.?\s*U\.?\s+z\s+\d{4}\s*r\.?\s*(?:poz\.?\s*\d+|Nr\s+\d+)/giu,
  new RegExp(
    `\\b(?:(?:uchwał\\p{L}{1,4}|wyrok\\p{L}{0,3}|postanowieni\\p{L}{1,3})\\s+(?:NSA|WSA(?:\\s+w\\s+\\p{Lu}\\p{L}{2,20})?|SN|TK)\\s+(?:z\\s+dnia|z)\\s+\\d{1,2}\\s+\\p{L}{3,12}\\s+\\d{4}\\s{0,2}r\\.?,?\\s{0,2})?(?:sygn\\.?\\s*akt\\s+)?${COURT_SIGNATURE_SOURCE}\\b`,
    'gu'
  ),
  /\bRozporządzeni[aeu]\s*\(?(?:UE|WE)\)?\s*\d{4}\/\d+/giu,
];

/**
 * Detects Polish statutory citations, legal acts, and court case signatures.
 */
export function detectLegalCitations(text: string): string[] {
  if (!text || !/\d/.test(text) || !/\s/.test(text)) return [];
  const found = new Set<string>();
  for (const regex of LEGAL_CITATION_PATTERNS) {
    regex.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = regex.exec(text)) !== null) {
      const cleaned = match[0]
        .replace(/\s+(?:wraz\s+z|w\s+brzmieniu|z\s+późn|zwan\p{L}+)\b.*$/iu, '')
        .replace(/[,;:\s]+$/, '')
        .trim();
      if (cleaned.length >= 6) {
        found.add(cleaned);
      }
    }
  }
  return Array.from(found);
}

const IGNORED_CAPITALIZED_TERMS = new Set([
  'Polska',
  'Polski',
  'Polsce',
  'Rzeczpospolita',
  'Rzeczypospolitej',
  'Warszawa',
  'Warszawie',
  'Warszawy',
  'Kraków',
  'Krakowie',
  'Krakowa',
  'Gdańsk',
  'Gdańsku',
  'Gdańska',
  'Wrocław',
  'Wrocławiu',
  'Wrocławia',
  'Poznań',
  'Poznaniu',
  'Poznania',
  'Katowice',
  'Katowicach',
  'Katowic',
  'Łódź',
  'Łodzi',
  'Łodzią',
  'Szczecin',
  'Szczecinie',
  'Szczecina',
  'Lublin',
  'Lublinie',
  'Lublina',
  'Bydgoszcz',
  'Bydgoszczy',
  'Białystok',
  'Białymstoku',
  'Rzeszów',
  'Rzeszowie',
  'Toruń',
  'Toruniu',
  'Kielce',
  'Kielcach',
  'Olsztyn',
  'Olsztynie',
  'Opole',
  'Opolu',
  'Gdynia',
  'Gdyni',
  'Sopot',
  'Sopocie',
  'KRS',
  'NIP',
  'REGON',
  'PESEL',
  'CEIDG',
  'ZUS',
  'GUS',
  'NBP',
  'UOKiK',
  'UODO',
  'PUODO',
  'KNF',
  'VAT',
  'PLN',
  'EUR',
  'USD',
  'RODO',
  'UE',
  'Krajowy',
  'Krajowego',
  'Krajowym',
  'Rejestr',
  'Rejestru',
  'Rejestrze',
  'Sądowy',
  'Sądowego',
  'Sądowym',
  'Przedsiębiorców',
  'Dziennik',
  'Dzienniku',
  'Dziennika',
  'Monitor',
  'Monitorze',
  'Urząd',
  'Urzędu',
  'Urzędzie',
  'Skarbowy',
  'Skarbowego',
  'Skarbowym',
  'Zakład',
  'Ubezpieczeń',
  'Społecznych',
  'Sp',
  'Spółka',
  'Spółki',
  'Spółce',
  'Spółkę',
  'Spółką',
  'Spółek',
  'Kodeks',
  'Kodeksu',
  'Kodeksie',
  'Kodeksem',
  'Kodeksowi',
  'Cywilny',
  'Cywilnego',
  'Cywilnym',
  'Cywilnemu',
  'Karny',
  'Karnego',
  'Pracy',
  'Handlowych',
  'Sąd',
  'Sądu',
  'Sądowi',
  'Sądem',
  'Sądzie',
  'Rejonowy',
  'Okręgowy',
  'Najwyższy',
  'Wydział',
  'Wydziału',
  'Wydziale',
  'Gospodarczy',
  'Gospodarczego',
  'Gospodarczym',
  'Załącznik',
  'Załącznika',
  'Załączniku',
  'Załączniki',
  'Załącznikiem',
  'Załączników',
  'Załącznikach',
  'Załącznikami',
  'Umowa',
  'Umowy',
  'Umowie',
  'Umowę',
  'Umową',
  'Umów',
  'Umowach',
  'Umowami',
  'Strona',
  'Strony',
  'Stronę',
  'Stroną',
  'Stronom',
  'Stronami',
  'Stronie',
  'Stron',
  'Członek',
  'Członka',
  'Członków',
  'Zarząd',
  'Zarządu',
  'Zarządem',
  'Zarządzie',
  'Prezes',
  'Prezesa',
  'Prokurent',
  'Prokurenta',
  'Każda',
  'Każdy',
  'Każde',
  'Każdej',
  'Każdego',
  'Wszystkie',
  'Wszystkich',
  'Niniejsza',
  'Niniejszej',
  'Niniejszą',
  'Niniejszym',
  'Internet',
  'Internecie',
  'Internetu',
  'Internetowych',
  'Internetowej',
  'Internetowego',
  'Państwo',
  'Państwa',
  'Państwu',
  'Państwem',
  'Pan',
  'Pana',
  'Panu',
  'Pani',
  'Panią',
  'Dzień',
  'Dnia',
  'Dni',
  'Dniach',
  'Ustawa',
  'Ustawy',
  'Ustawie',
  'Ustawę',
  'Ustawą',
  'Ustaw',
  'Rozporządzenie',
  'Rozporządzenia',
  'Rozporządzeniu',
  'Rozporządzeniem',
  'Prawa',
  'Prawo',
  'Specyfikacja',
  'Specyfikacji',
  'Systems',
  'FinTech',
  'Jan',
  'Anna',
  'Marek',
  'Piotr',
  'Katarzyna',
  'Kowalski',
  'Nowak',
  'Wiśniewski',
  'Zieliński',
  'Styczeń',
  'Luty',
  'Marzec',
  'Kwiecień',
  'Maj',
  'Czerwiec',
  'Lipiec',
  'Sierpień',
  'Wrzesień',
  'Październik',
  'Listopad',
  'Grudzień',
]);

const VARIANT_GROUPS: Array<{ canonical: string; group: string[]; label: string; kind: 'role' | 'commercial' }> = [
  {
    canonical: 'Zamawiający',
    group: ['Zamawiający', 'Zleceniodawca', 'Usługobiorca'],
    label: 'Zamawiający / Zleceniodawca',
    kind: 'role',
  },
  {
    canonical: 'Wykonawca',
    group: ['Wykonawca', 'Zleceniobiorca', 'Usługodawca'],
    label: 'Wykonawca / Zleceniobiorca',
    kind: 'role',
  },
  {
    canonical: 'Wynagrodzenie',
    group: ['Wynagrodzenie', 'Opłata', 'Honorarium'],
    label: 'Wynagrodzenie / Opłata',
    kind: 'commercial',
  },
];

function normalizePolishStem(word: string): string {
  const clean = word.trim().toLowerCase();
  if (clean.length <= 4) return clean;
  // Verbal nouns in "-enie" ("Zamówienie" / "Zamówieniem" / "Zamówieniu" / "Zamówienia" / "Zamówień") collapse to one stem.
  const enie = clean.replace(/(?:eni(?:e|a|u|em|ach|ami|om)|eń)$/u, 'en');
  if (enie !== clean) return enie;
  // Participial roles ("Zamawiający", "Zamawiającego", "Zamawiającą") collapse to one stem...
  const participle = clean.replace(/jąc(?:ego|emu|ych|ymi|ym|ą|y|a|e)$/u, 'ją');
  if (participle !== clean) return participle;
  // Polish abstract nouns in "-ość" ("Własność" / "Własności" / "Własnością") collapse to one stem.
  const osc = clean.replace(/ości(?:ach|ami|om|ą|i)?$/u, 'ość');
  if (osc !== clean) return osc;
  // Feminine/neuter "-cja" / "-sja" / "-zja" ("Promocja" / "Promocji" / "Promocję" / "Promocjach").
  const cja = clean.replace(/([csz])j(?:ach|ami|om|ę|ą|i|e|a|o)$/u, '$1j');
  if (cja !== clean) return cja;
  // ...while nouns ("Wykonawca", "Wykonawcą", "Wykonawcy") must keep the stem-final "c".
  return clean.replace(
    // "-owi" (masculine dative: "Producentowi" / "Klientowi") is listed first and is longer than the single-letter endings.
    /(owi|ego|emu|ych|ymi|ich|imi|ach|ami|ów|om|em|ej|ym|im|ie|iu|ia|ią|ę|ą|y|i|a|u|e)$/u,
    ''
  );
}


const LEGAL_FORM_ANCHOR_RE = /S\.A\.|[Ss]p\.?\s{0,3}[Zz]\s{0,3}o\.o\.|[Ss]p\.\s{0,3}j\.|[Ss]p\.\s{0,3}k\./gu;
const COMPANY_TOKEN_CHAR_RE = /[\p{L}0-9-]/u;
const MAX_COMPANY_TOKEN_LENGTH = 60;
const MAX_COMPANY_TOKENS = 4;

/**
 * Blanks out company names that precede a legal form (S.A., Sp. z o.o., sp. j., sp. k.).
 * Linear: scans backwards from each legal-form anchor over at most 4 capitalised tokens,
 * instead of a forward regex with nested quantifiers (quadratic backtracking on long letter runs).
 */
function maskCompanyNames(text: string): string {
  if (!text) return text;
  let out: string[] | null = null;
  for (const anchor of text.matchAll(LEGAL_FORM_ANCHOR_RE)) {
    let pos = anchor.index ?? 0;
    let start = -1;
    for (let tokens = 0; tokens < MAX_COMPANY_TOKENS; tokens += 1) {
      let ws = pos;
      while (ws > 0 && /\s/u.test(text[ws - 1])) ws -= 1;
      if (ws === pos) break; // tokens must be separated from what follows by whitespace
      let tokenStart = ws;
      while (
        tokenStart > 0 &&
        ws - tokenStart < MAX_COMPANY_TOKEN_LENGTH &&
        COMPANY_TOKEN_CHAR_RE.test(text[tokenStart - 1])
      ) {
        tokenStart -= 1;
      }
      if (tokenStart === ws || ws - tokenStart < 2) break;
      if (tokenStart > 0 && COMPANY_TOKEN_CHAR_RE.test(text[tokenStart - 1])) break; // overlong token
      if (!/[A-ZĄĆĘŁŃÓŚŹŻ]/u.test(text[tokenStart])) break;
      start = tokenStart;
      pos = tokenStart;
    }
    if (start >= 0) {
      out ??= text.split('');
      for (let i = start; i < (anchor.index ?? 0); i += 1) out[i] = ' ';
    }
  }
  const finalOut = out as string[] | null;
  return finalOut ? finalOut.join('') : text;
}

const STREET_PREFIX_RE = /\b(?:ul|al|pl|os)\./giu;
const POSTAL_CODE_RE = /\b\d{2}-\d{3}\b/gu;
const REPRESENTATIVE_ANCHOR_RE =
  /\b(?:reprezentowan\p{L}{1,3}\s{1,3}przez|działając\p{L}{1,3}\s{1,3}przez|w\s{1,3}imieniu\s{1,3}któr\p{L}{1,3}\s{1,3}działa(?:ją)?)\b/giu;
const CAP_WORD_RE = /^[A-ZĄĆĘŁŃÓŚŹŻ][\p{L}-]{1,40}$/u;

/**
 * Blanks out Polish street names (`ul. ...`, `al. ...`, `pl. ...`, `os. ...`), city names right after a
 * Polish postal code (`02-222 ...`), and personal names of party representatives (`reprezentowaną przez ...`)
 * before the undefined-term audit runs. Linear O(n) scanner, preserving string length.
 */
function maskPolishAddressesAndRepresentatives(text: string): string {
  if (!text) return text;
  let out: string[] | null = null;
  const blank = (from: number, to: number) => {
    const buf = out ?? (out = text.split(''));
    for (let i = from; i < to; i += 1) buf[i] = ' ';
  };

  // Scan forward from `start` over capitalized tokens (up to `maxTokens`), optionally bridging Polish
  // connectors (`i`, `oraz`, `,`) when `allowConnectors` is true (for multiple party representatives).
  const maskCapitalizedRun = (start: number, maxTokens: number, allowConnectors: boolean) => {
    let pos = start;
    let maskedTokens = 0;
    while (pos < text.length && maskedTokens < maxTokens) {
      while (pos < text.length && /\s/u.test(text[pos])) pos += 1;
      if (pos >= text.length) break;
      if (allowConnectors && text[pos] === ',') {
        pos += 1;
        continue;
      }
      const tokenStart = pos;
      while (pos < text.length && /[\p{L}-]/u.test(text[pos])) pos += 1;
      if (pos === tokenStart) break;
      const token = text.slice(tokenStart, pos);
      if (allowConnectors && (token === 'i' || token === 'oraz')) {
        continue;
      }
      if (!CAP_WORD_RE.test(token)) break;
      blank(tokenStart, pos);
      maskedTokens += 1;
    }
  };

  if (text.includes('.')) {
    for (const m of text.matchAll(STREET_PREFIX_RE)) {
      const end = (m.index ?? 0) + m[0].length;
      maskCapitalizedRun(end, 4, false);
    }
  }
  if (text.includes('-')) {
    for (const m of text.matchAll(POSTAL_CODE_RE)) {
      const end = (m.index ?? 0) + m[0].length;
      maskCapitalizedRun(end, 2, false);
    }
  }
  if (/przez|imieniu/i.test(text)) {
    for (const m of text.matchAll(REPRESENTATIVE_ANCHOR_RE)) {
      const end = (m.index ?? 0) + m[0].length;
      maskCapitalizedRun(end, 8, true);
    }
  }

  const finalOut = out as string[] | null;
  return finalOut ? finalOut.join('') : text;
}

function auditDefinitions(entries: FlatParagraphEntry[]): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];

  const definedTerms = new Map<
    string,
    { term: string; stem: string; anchorId: string; locationLabel: string; count: number }
  >();

  const defPatterns: RegExp[] = [
    // QA R3 P0: bounded non-overlapping whitespace (\s{1,4}) prevents quadratic backtracking on "dalej" + 60k spaces.
    /(?:zwan\p{L}{0,4}\s{1,4}dalej|dalej(?:\s{1,4}(?:jako:?|lub))?)\s{1,4}[„"«“]([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,45})[”"»]/gu,
    // Parenthetical standalone definitions: („Umowa”) / (“Umowa Usługowa”) / (dalej: „Umowa”)
    /\(\s{0,4}(?:dalej:?\s{0,4})?[„"«“]([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,45})[”"»]\s{0,4}\)/gu,
    // Quoted definition with explicit verb: „Term” – oznacza ...
    /[„"«“]([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,45})[”"»]\s{0,4}(?:[–—-]\s{0,4})?(?:oznacza|należy\s{1,4}rozumieć|rozumie\s{1,4}się|Strony\s{1,4}rozumieją|stanowi)/gu,
  ];
  // Dual aliases: „Spółka” lub „Zamawiający” (only scanned when "lub"/"albo" appears)
  const dualAliasRx =
    /[„"«“][A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,45}[”"»]\s{1,4}(?:lub|albo)\s{1,4}[„"«“]([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,45})[”"»]/gu;
  // Unquoted Polish glossary line: "Usługi – łącznie czynności..." / "Gwarancja Satysfakcji – wydłużona..."
  // Checked only against the first 120 chars of a paragraph (O(1), never scans huge letter runs).
  const unquotedGlossaryRx =
    /^(?:\d+[.)]\s{1,3}|[a-z][.)]\s{1,3}|[•–—-]\s{1,3})?([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}-]{2,25}(?:\s{1,2}[A-ZĄĆĘŁŃÓŚŹŻ][\p{L}-]{2,25}){0,2})\s{1,3}[–—-]\s{1,3}[\p{Ll}]/u;

  const registerDef = (rawTerm: string, entry: FlatParagraphEntry) => {
    const term = rawTerm.trim();
    const termWords = term.split(/\s+/).filter(Boolean);
    if (
      !termWords.length
      || IGNORED_CAPITALIZED_TERMS.has(term)
      || termWords.every((w) => IGNORED_CAPITALIZED_TERMS.has(w))
    ) {
      return;
    }
    const key = term.toLowerCase();
    if (!definedTerms.has(key)) {
      definedTerms.set(key, {
        term,
        stem: termWords.map(normalizePolishStem).join(' '),
        anchorId: entry.anchorId,
        locationLabel: entry.locationLabel,
        count: 0,
      });
    }
  };

  for (const entry of entries) {
    if (/[„"«“]/.test(entry.text)) {
      for (const rx of defPatterns) {
        rx.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = rx.exec(entry.text)) !== null) {
          registerDef(m[1], entry);
        }
      }
      if (entry.text.includes('lub') || entry.text.includes('albo')) {
        dualAliasRx.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = dualAliasRx.exec(entry.text)) !== null) {
          registerDef(m[1], entry);
        }
      }
    }
    const headMatch = unquotedGlossaryRx.exec(entry.text.slice(0, 120));
    if (headMatch) {
      registerDef(headMatch[1], entry);
    }
  }

  // QA R3 P1: index defined terms by first-word stem once so counting & mid-sentence lookup stay O(totalChars),
  // never O(entries × definedTerms) (3 000 unique definitions used to take >10 s).
  type DefEntry = { term: string; stem: string; anchorId: string; locationLabel: string; count: number };
  const defsByFirstStem = new Map<string, DefEntry[]>();
  const shortMultiWordDefs: Array<{ def: DefEntry; stemWords: string[] }> = [];
  const definedFirstStems = new Set<string>();
  const definedMultiWordPairs = new Set<string>();
  const definedTermsLower = new Set<string>();
  for (const def of definedTerms.values()) {
    const stemWords = def.stem.split(/\s+/).filter(Boolean);
    const firstStem = stemWords[0] ?? '';
    definedTermsLower.add(def.term.toLowerCase());
    if (stemWords.length >= 2) {
      for (let i = 0; i < stemWords.length - 1; i += 1) {
        definedMultiWordPairs.add(`${stemWords[i]} ${stemWords[i + 1]}`);
      }
    }
    if (firstStem) {
      definedFirstStems.add(firstStem);
      if (firstStem.length >= 4) {
        const bucket = defsByFirstStem.get(firstStem);
        if (bucket) bucket.push(def);
        else defsByFirstStem.set(firstStem, [def]);
      } else if (stemWords.length >= 2) {
        shortMultiWordDefs.push({ def, stemWords });
      }
    }
  }

  const midSentenceUsages = new Map<
    string,
    { term: string; anchorId: string; stableId?: string; locationLabel: string; excerpt: string; count: number }
  >();

  const allVariantMatches = new Map<
    string,
    {
      kind: 'role' | 'commercial';
      items: Map<string, { variant: string; anchorId: string; stableId?: string; locationLabel: string; excerpt: string; count: number }>;
    }
  >();

  const variantMatchers = VARIANT_GROUPS.map((vg) => ({
    label: vg.label,
    kind: vg.kind,
    variants: vg.group.map((variant) => {
      const stem = normalizePolishStem(variant);
      return { variant, re: new RegExp(`\\b${variant[0]}${stem.slice(1)}\\p{L}*`, 'gu') };
    }),
  }));

  const anyVariantPrefixRe =
    /\b(?:Zamawiając|Zleceniodawc|Usługobiorc|Wykonawc|Zleceniobiorc|Usługodawc|Wynagrodzeni|Opłat|Honorari)/u;

  for (const entry of entries) {
    if (defsByFirstStem.size > 0) {
      // Hyphenated words ("Know-how", "Sub-procesor") are counted both as one compound and per part; the
      // pattern has no overlapping quantifiers (letters / hyphen are disjoint), so it stays linear.
      for (const wordMatch of entry.text.matchAll(/\p{L}+(?:-\p{L}+)*/gu)) {
        const word = wordMatch[0];
        if (!word.includes('-')) {
          if (word.length < 4) continue;
          const defs = defsByFirstStem.get(normalizePolishStem(word));
          if (defs) for (const def of defs) def.count += 1;
          continue;
        }
        const compoundDefs = defsByFirstStem.get(normalizePolishStem(word));
        if (compoundDefs) for (const def of compoundDefs) def.count += 1;
        for (const part of word.split('-')) {
          if (part.length < 4) continue;
          const partDefs = defsByFirstStem.get(normalizePolishStem(part));
          if (partDefs) for (const def of partDefs) def.count += 1;
        }
      }
    }
    if (shortMultiWordDefs.length > 0) {
      const entryStems = Array.from(entry.text.matchAll(/\p{L}{2,}/gu), (wm) => normalizePolishStem(wm[0]));
      for (const { def, stemWords } of shortMultiWordDefs) {
        for (let i = 0; i <= entryStems.length - stemWords.length; i += 1) {
          let allMatch = true;
          for (let k = 0; k < stemWords.length; k += 1) {
            if (entryStems[i + k] !== stemWords[k]) {
              allMatch = false;
              break;
            }
          }
          if (allMatch) def.count += 1;
        }
      }
    }

    if (anyVariantPrefixRe.test(entry.text)) {
      for (const vg of variantMatchers) {
        for (const { variant, re } of vg.variants) {
          re.lastIndex = 0;
          let matchCount = 0;
          let firstMatchIdx = -1;
          let m: RegExpExecArray | null;
          while ((m = re.exec(entry.text)) !== null) {
            if (firstMatchIdx < 0) firstMatchIdx = m.index;
            matchCount += 1;
          }
          if (matchCount > 0) {
            let groupBucket = allVariantMatches.get(vg.label);
            if (!groupBucket) {
              groupBucket = { kind: vg.kind, items: new Map() };
              allVariantMatches.set(vg.label, groupBucket);
            }
            const existing = groupBucket.items.get(variant);
            if (existing) {
              existing.count += matchCount;
            } else {
              groupBucket.items.set(variant, {
                variant,
                anchorId: entry.anchorId,
                stableId: entry.stableId,
                locationLabel: entry.locationLabel,
                excerpt: makeExcerpt(entry.text, Math.max(0, firstMatchIdx), variant.length),
                count: matchCount,
              });
            }
          }
        }
      }
    }

    if (entry.paragraph.style === 'Heading1' || entry.paragraph.style === 'Heading2') {
      continue;
    }

    // Mask company names, street addresses, and party representative names before sentence splitting.
    const maskedParagraph = maskPolishAddressesAndRepresentatives(maskCompanyNames(entry.text));
    const sentences = maskedParagraph.split(/(?<=[.!?;:])\s+/);
    const rawSentences = entry.text.split(/(?<=[.!?;:])\s+/);
    for (let sIdx = 0; sIdx < sentences.length; sIdx += 1) {
      const sentence = sentences[sIdx]!;
      const rawSentence = rawSentences[sIdx] ?? sentence;
      let masked = /[„"«“]/.test(sentence)
        ? sentence.replace(/[„"«“][^”"»]{1,60}[”"»]/g, (m) => ' '.repeat(m.length))
        : sentence;
      if (sIdx === 0) {
        const glossHead = unquotedGlossaryRx.exec(masked.slice(0, 120));
        if (glossHead) {
          const headEnd = glossHead[0].length - 1;
          masked = ' '.repeat(headEnd) + masked.slice(headEnd);
        }
      }

      // Each word may carry hyphenated segments ("Know-how", "Sub-procesor"); a capitalised half of such a
      // compound is never matched on its own (no `-` directly after a letter in the lookbehind, no `-\p{L}` after).
      const phraseRx =
        /(?<=[\s(,–—]|(?<![\p{L}\d])-)([A-ZĄĆĘŁŃÓŚŹŻ][\p{Ll}]{2,}(?:-\p{L}{1,40}){0,4}(?:\s+[A-ZĄĆĘŁŃÓŚŹŻ][\p{Ll}]{2,}(?:-\p{L}{1,40}){0,4})?)(?![\p{L}\d])(?!-\p{L})(?=[\s.,;:)!?–—-]|$)/gu;
      // A hyphenated candidate counts as known when any of its parts is an ignored/defined term.
      const hyphenPartKnown = (w: string): boolean =>
        w.includes('-') &&
        w.split('-').some(
          (seg) =>
            seg.length >= 3 &&
            (IGNORED_CAPITALIZED_TERMS.has(seg) ||
              IGNORED_CAPITALIZED_TERMS.has(seg[0]!.toUpperCase() + seg.slice(1)) ||
              definedFirstStems.has(normalizePolishStem(seg)))
        );
      let m: RegExpExecArray | null;
      while ((m = phraseRx.exec(masked)) !== null) {
        if (m.index <= 2) continue;

        const beforeSlice = sentence.slice(0, m.index).trim();
        if (
          !beforeSlice ||
          /^(?:§\s*\d+[a-z]?\.?|\d+\.|[a-z]\)|ust\.\s*\d+|pkt\s*\d+|–|-)$/i.test(beforeSlice)
        ) {
          continue;
        }
        if (/Załącznik\s+nr\s+\d+\s*[–—-]\s*$/i.test(beforeSlice)) {
          continue;
        }

        let candidate = m[1].trim();
        const words = candidate.split(/\s+/);

        if (words.length === 2) {
          const w0Stem = normalizePolishStem(words[0]);
          const w1Stem = normalizePolishStem(words[1]);
          if (definedMultiWordPairs.has(`${w0Stem} ${w1Stem}`)) continue;
          const w0Known =
            IGNORED_CAPITALIZED_TERMS.has(words[0]) ||
            definedFirstStems.has(w0Stem) ||
            hyphenPartKnown(words[0]);
          const w1Known =
            IGNORED_CAPITALIZED_TERMS.has(words[1]) ||
            definedFirstStems.has(w1Stem) ||
            hyphenPartKnown(words[1]);
          if (w0Known && w1Known) continue;
          if (w0Known && !w1Known) candidate = words[1];
          else if (!w0Known && w1Known) candidate = words[0];
        }

        const finalWords = candidate.split(/\s+/);
        if (finalWords.every((w) => IGNORED_CAPITALIZED_TERMS.has(w))) continue;
        if (IGNORED_CAPITALIZED_TERMS.has(candidate)) continue;

        const candStems = finalWords.map(normalizePolishStem);
        const isDefined =
          definedFirstStems.has(candStems[0] ?? '') ||
          definedTermsLower.has(candidate.toLowerCase()) ||
          hyphenPartKnown(finalWords[0] ?? '');

        if (!isDefined) {
          const key = candStems.join(' ');
          const existing = midSentenceUsages.get(key);
          if (existing) {
            existing.count += 1;
          } else {
            midSentenceUsages.set(key, {
              term: candidate,
              anchorId: entry.anchorId,
              stableId: entry.stableId,
              locationLabel: entry.locationLabel,
              excerpt: rawSentence
                .slice(Math.max(0, m.index - 35), m.index + candidate.length + 45)
                .trim(),
              count: 1,
            });
          }
        }
      }
    }
  }

  let idx = 1;

  for (const item of midSentenceUsages.values()) {
    const isMultiWord = item.term.includes(' ');
    if (!isMultiWord && item.count < 2) continue;
    findings.push({
      id: `def_undef_${idx++}`,
      category: 'definitions',
      severity: 'info',
      ruleId: 'def_undefined',
      title:
        item.count >= 2
          ? `Niezdefiniowany termin: „${item.term}” (${item.count}×)`
          : `Niezdefiniowany termin: „${item.term}”`,
      description: `Termin pisany Wielką Literą w środku zdania nie posiada jawnej definicji w tekście umowy. Dodaj definicję lub zapisz małą literą.`,
      anchorId: item.anchorId,
      stableId: item.stableId,
      locationLabel: item.locationLabel,
      excerpt: `…${item.excerpt}…`,
      occurrences: item.count,
    });
  }

  for (const def of definedTerms.values()) {
    if (def.count <= 1) {
      findings.push({
        id: `def_unused_${idx++}`,
        category: 'definitions',
        severity: 'info',
        ruleId: 'def_unused',
        title: `Nieużywana definicja: „${def.term}”`,
        description: `Termin został zdefiniowany w ${def.locationLabel}, ale nie występuje nigdzie dalej w treści dokumentu.`,
        anchorId: def.anchorId,
        locationLabel: def.locationLabel,
        excerpt: `Zdefiniowano jako „${def.term}” (0 dalszych użyć)`,
      });
    }
  }

  for (const [label, bucket] of allVariantMatches.entries()) {
    const sorted = Array.from(bucket.items.values()).sort((a, b) => b.count - a.count);
    if (sorted.length > 1) {
      const dominant = sorted[0];
      const severity = bucket.kind === 'commercial' ? 'info' : 'warning';
      for (const minor of sorted.slice(1)) {
        findings.push({
          id: `def_var_${idx++}`,
          category: 'definitions',
          severity,
          ruleId: 'def_variant',
          title: `Niespójne nazewnictwo stron/pojęć (${label}): „${minor.variant}” (${minor.count}×) obok „${dominant.variant}” (${dominant.count}×)`,
          description: `W dokumencie przeważa określenie „${dominant.variant}” (${dominant.count}×), a w tym miejscu użyto „${minor.variant}” (${minor.count}×). Sprawdź, czy chodzi o to samo pojęcie i czy zapis nie pochodzi z innego wzoru.`,
          anchorId: minor.anchorId,
          stableId: minor.stableId,
          locationLabel: minor.locationLabel,
          excerpt: minor.excerpt,
          occurrences: minor.count,
        });
      }
    }
  }

  return findings;
}

function countForm(count: number, singular: string, plural: string): string {
  return count === 1 ? singular : plural;
}

export function trackedChangePlaceholder(change: {
  kind: string;
  newText: string;
  partName?: string;
}): string | undefined {
  if (change.newText || change.partName || change.kind !== 'delete') return undefined;
  return 'Usunięcie fragmentu bez tekstu zastępczego';
}

/**
 * QA R4 (real Word files): what a change with no text at all is, so the lawyer never decides on an empty card
 * (a paragraph mark, a comment reference, a picture or a field inside an insertion or deletion).
 */
export function emptyChangeDescription(change: { kind: string; oldText: string; newText: string; changeId: string }): string | undefined {
  if (change.oldText || change.newText) return undefined;
  if (/:w:ins:\d+$/.test(change.changeId)) return 'Wstawienie znaku końca akapitu (podział akapitu), bez tekstu';
  if (/:w:del:\d+$/.test(change.changeId)) return 'Usunięcie znaku końca akapitu (połączenie z następnym akapitem), bez tekstu';
  if (change.kind === 'insert_paragraph') return 'Wstawienie pustego akapitu';
  return change.kind === 'delete'
    ? 'Usunięcie elementu bez tekstu (np. odwołania do komentarza, obrazu lub pola)'
    : 'Wstawienie elementu bez tekstu (np. odwołania do komentarza, obrazu lub pola)';
}

/**
 * ADR-043 Cross-Reference Audit (PRD review pkt 3B):
 * Distinguishes plain-text numbered sections from Word auto-numbered sections (<w:numPr>).
 * Never fabricates false "broken reference" errors when a section/ustęp is auto-numbered by Word;
 * instead produces a clickable unchecked entry and an exact factual sentence with named units.
 */
const STATUTORY_PARAGRAPH_LOOKBACK = 90;
const STATUTORY_ARTICLE_BEFORE_RE =
  /\b(?:art|arts)\.?\s*\d+[a-z]?(?:\s*(?:§|ust\.?|pkt|lit\.?)\s*\d*[a-z]?){0,6}(?:\s*(?:,|i|oraz|lub|albo|-|–)\s*§\s*\d+[a-z]?(?:\s*ust\.?\s*\d+)?){0,4}(?:\s*(?:,|i|oraz|lub|albo|-|–))?\s*$/iu;

/**
 * "art. 483 § 1 k.c." — a § that belongs to a statutory article is not a reference to a contract section.
 */
function isStatutoryParagraphReference(text: string, index: number): boolean {
  const before = text.slice(Math.max(0, index - STATUTORY_PARAGRAPH_LOOKBACK), index);
  return STATUTORY_ARTICLE_BEFORE_RE.test(before);
}

function auditCrossReferences(entries: FlatParagraphEntry[]): {
  findings: LegalAuditFinding[];
  summary: CrossRefAuditSummary;
} {
  const findings: LegalAuditFinding[] = [];
  const sections = new Map<string, Set<string>>();
  const annexes = new Set<string>();
  let annexPositionCount = 0;
  const sectionDefinitions = new Map<string, RegExpMatchArray>();
  const annexDefinitions = new Map<string, Set<number>>();
  const automaticSubsections = new Set<string>();
  const automaticSections = new Map<string, { start: number; count: number }>();
  let currentSection: string | undefined;
  let currentSectionList: { numId: string; level: number } | undefined;

  for (const { text, anchorId, paragraph } of entries) {
    // A reference used as the subject of a sentence need not be a heading ("§ 1 stosuje się odpowiednio.").
    // Accept standard "§ 1.", Word Heading* styles, standalone "§ 1", and short dotless titles ("§1 Definicje").
    const trimmed = text.trim();
    const heading =
      text.match(/^\s*(§\s*(\d+[a-z]?))(?=\.(?!\d))/i) ??
      (paragraph.style.startsWith('Heading') ? text.match(/^\s*(§\s*(\d+[a-z]?))\b/i) : null) ??
      text.match(/^\s*(§\s*(\d+[a-z]?))\s*$/i) ??
      (trimmed.length <= 90 && !/[.?!;]$/.test(trimmed)
        ? text.match(/^\s*(§\s*(\d+[a-z]?))(?=\s+(?:[–—:-]\s*)?[A-ZĄĆĘŁŃÓŚŹŻ])/i)
        : null);
    const annexEntries: Array<{ num: string; index: number }> = [];
    const seenAnnexOffsets = new Set<number>();
    for (const m of text.matchAll(/Załącznik\s+nr\s+(\d+)\s*[–—:-]/gi)) {
      if (m.index !== undefined) {
        seenAnnexOffsets.add(m.index);
        annexEntries.push({ num: m[1], index: m.index });
      }
    }
    const annexHeadingMatch =
      /^\s*(?:\d+[.)]\s{1,3}|[a-z][.)]\s{1,3}|[•–—-]\s{1,3})?(Załącznik\s+nr\s+(\d+))(?=\s*(?:\.(?!\d)|[–—:-]|\(|$)|\s+do\s+(?:niniejszej\s+)?umow|\s+[„"«A-ZĄĆĘŁŃÓŚŹŻ])/iu.exec(
        text
      );
    if (annexHeadingMatch && trimmed.length <= 140) {
      const matchOffset = text.indexOf(annexHeadingMatch[1]);
      if (matchOffset >= 0 && !seenAnnexOffsets.has(matchOffset)) {
        seenAnnexOffsets.add(matchOffset);
        annexEntries.push({ num: annexHeadingMatch[2], index: matchOffset });
      }
    }
    const automatic = Boolean(paragraph.hasAutoNumbering && /^\s*§\s*%\d/.test(paragraph.numberingLevelText ?? ''));
    if (automatic) {
      const start = paragraph.numberingStart ?? 1;
      const key = `${paragraph.numId}:${paragraph.ilvl ?? 0}`;
      const range = automaticSections.get(key) ?? { start, count: 0 };
      range.count += 1;
      automaticSections.set(key, range);
    }

    if (heading) {
      currentSection = heading[2].toLowerCase();
      sectionDefinitions.set(anchorId, heading);
      if (!sections.has(currentSection)) sections.set(currentSection, new Set());
      const inlineUst = text.slice(heading[0].length).match(/^\.?\s+(\d+)\./);
      if (inlineUst) sections.get(currentSection)!.add(inlineUst[1]);
      currentSectionList = automatic && paragraph.numId
        ? { numId: paragraph.numId, level: paragraph.ilvl ?? 0 }
        : undefined;
    } else if (automatic || annexEntries.length > 0) {
      currentSection = undefined;
      currentSectionList = undefined;
    } else if (currentSection) {
      const sub = text.match(/^\s*(?:ust\.?\s*)?(\d+)\.(?:\s|$)/i);
      if (sub) sections.get(currentSection)!.add(sub[1]);
      if (
        currentSectionList && paragraph.hasAutoNumbering &&
        paragraph.numId === currentSectionList.numId &&
        (paragraph.ilvl ?? 0) === currentSectionList.level + 1 &&
        /%\d/.test(paragraph.numberingLevelText ?? '')
      ) {
        automaticSubsections.add(currentSection);
      }
    }
    if (annexEntries.length > 0) {
      annexPositionCount += annexEntries.length;
      annexDefinitions.set(anchorId, new Set(annexEntries.map((annex) => annex.index)));
      for (const annex of annexEntries) annexes.add(annex.num);
    }
  }

  let totalReferencesFound = 0;
  let checkedReferences = 0;
  let brokenReferences = 0;
  let uncheckedAutoNumberedCount = 0;

  function record(
    entry: FlatParagraphEntry,
    match: RegExpMatchArray,
    outcome: 'checked' | 'broken' | 'unchecked' | 'automatic',
    description?: string,
    title?: string,
    kind: 'section' | 'annex' = 'section'
  ) {
    totalReferencesFound += 1;
    if (outcome === 'checked' || outcome === 'broken') checkedReferences += 1;
    if (outcome === 'broken') brokenReferences += 1;
    if (outcome === 'automatic') uncheckedAutoNumberedCount += 1;
    if (!description) return;

    const offset = match.index ?? 0;
    const ruleId: LegalAuditRuleId =
      outcome === 'automatic'
        ? 'xref_autonum'
        : outcome === 'unchecked'
          ? 'xref_unchecked'
          : kind === 'annex'
            ? 'xref_annex'
            : 'xref_section';
    findings.push({
      id: `xref_${totalReferencesFound}`,
      category: 'cross_refs',
      severity: outcome === 'broken' ? 'error' : 'info',
      ruleId,
      title: title ?? `${outcome === 'broken' ? 'Niezgodność numeracji' : 'Odesłanie niesprawdzone'}: ${match[0]}`,
      description,
      anchorId: entry.anchorId,
      stableId: entry.stableId,
      locationLabel: entry.locationLabel,
      excerpt: entry.text.slice(Math.max(0, offset - 35), offset + match[0].length + 45).trim(),
      isAutoNumberedUnchecked: outcome === 'automatic' || undefined,
    });
  }

  const automaticRanges = [...automaticSections.values()];
  const automaticParagraphCount = automaticRanges.reduce((count, range) => count + range.count, 0);
  const automaticDescription = countForm(automaticParagraphCount,
    'Wykryto jeden akapit z numeracją Worda w formacie paragrafu (§). Kod nie potwierdza jego numeru.',
    'Wykryto akapity z numeracją Worda w formacie paragrafu (§). Kod nie wylicza numerów tych paragrafów.');

  for (const entry of entries) {
    const sectionDefinition = sectionDefinitions.get(entry.anchorId);
    for (const match of entry.text.matchAll(/§\s*(\d+[a-z]?)\b(?:\s+ust\.?\s*(\d+))?/gi)) {
      if (sectionDefinition && match.index < sectionDefinition[0].length) continue;
      if (isStatutoryParagraphReference(entry.text, match.index)) continue;
      const section = match[1].toLowerCase();
      const subsection = match[2];
      const subsections = sections.get(section);

      if (!subsections) {
        const number = Number(section);
        if (automaticRanges.some(({ start, count }) => start <= number && number < start + count)) {
          record(entry, match, 'automatic', `Nie wykryto jawnego nagłówka § ${section}. ${automaticDescription}`);
        } else if (sections.size === 0 && automaticRanges.length === 0) {
          record(entry, match, 'unchecked', 'Kod nie wykrył jawnych nagłówków paragrafów, z którymi mógłby porównać odesłanie.');
        } else if (sections.size === 0) {
          record(entry, match, 'broken', `Nie wykryto jawnego nagłówka paragrafu, z którym kod mógłby porównać odesłanie do § ${section}.`);
        } else if (sections.size === 1) {
          record(entry, match, 'broken', `W wykrytym jawnym nagłówku paragrafu nie znaleziono § ${section}.`);
        } else {
          record(entry, match, 'broken', `W wykrytych jawnych nagłówkach paragrafów nie znaleziono § ${section}.`);
        }
      } else if (!subsection || subsections.has(subsection)) {
        record(entry, match, 'checked');
      } else if (automaticSubsections.has(section)) {
        record(entry, match, 'automatic', `W § ${section} wykryto numerację Worda na poziomie ustępów. Kod nie wylicza numerów tych ustępów.`);
      } else if (subsections.size === 0) {
        record(entry, match, 'unchecked', `W § ${section} nie wykryto jawnej numeracji ustępów, z którą kod mógłby porównać odesłanie.`);
      } else {
        const label = countForm(subsections.size, 'wykryty numer ustępu', 'wykryte numery ustępów');
        record(entry, match, 'broken', `W § ${section} nie wykryto jawnego ust. ${subsection} (${label}: ${[...subsections].join(', ')}).`);
      }
    }

    const annexDefinition = annexDefinitions.get(entry.anchorId);
    for (const match of entry.text.matchAll(/Załącznik(?:a|u|iem|owi|ów)?\s+nr\s+(\d+)/gi)) {
      if (annexDefinition?.has(match.index)) continue;
      const number = match[1];
      if (annexes.size === 0) {
        record(entry, match, 'unchecked', 'Kod nie wykrył pozycji wykazu załączników, z którymi mógłby porównać odesłanie.', undefined, 'annex');
      } else if (annexes.has(number)) {
        record(entry, match, 'checked', undefined, undefined, 'annex');
      } else {
        const location = countForm(annexPositionCount, 'W wykrytej pozycji', 'W wykrytych pozycjach');
        const label = countForm(annexes.size, 'wykryty numer załącznika', 'wykryte numery załączników');
        record(entry, match, 'broken', `${location} wykazu załączników nie znaleziono nr ${number} (${label}: ${[...annexes].join(', ')}).`, `Niezgodność z wykazem: Załącznik nr ${number}`, 'annex');
      }
    }
  }

  const uncheckedReferences = totalReferencesFound - checkedReferences;
  return {
    findings,
    summary: {
      totalReferencesFound,
      checkedReferences,
      brokenReferences,
      uncheckedReferences,
      uncheckedAutoNumberedCount,
      summarySentence: `Audyt policzył wystąpienia odesłań. Liczba sprawdzonych wystąpień: ${checkedReferences}, liczba wystąpień z niezgodnością: ${brokenReferences}, liczba niesprawdzonych wystąpień: ${uncheckedReferences}, w tym liczba wystąpień pominiętych z powodu numeracji automatycznej Worda: ${uncheckedAutoNumberedCount}.`,
    },
  };
}

function hasNegativeVerificationCheck(v: CitationVerification): boolean {
  return Array.isArray(v.checks) && v.checks.some((c) => {
    const status = c?.status;
    return status === 'not_found' || status === 'mismatch' || status === 'repealed';
  });
}

function auditCitations(
  model: DocumentModel,
  entries: FlatParagraphEntry[],
  ownAuthors: ReadonlySet<string>,
): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;
  const seen = new Set<string>();

  // 1. Collect explicit Trop verifications attached to paragraphs/segments first
  for (const entry of entries) {
    const attachedVerifs = new Map<string, CitationVerification>();
    for (const seg of entry.paragraph.segments) {
      for (const v of seg.verifications ?? []) {
        attachedVerifs.set(citationLookupKey(v.citation.text), v);
      }
    }
    for (const v of entry.paragraph.verifications ?? []) {
      attachedVerifs.set(citationLookupKey(v.citation.text), v);
    }

    const cites = detectLegalCitations(entry.text);
    for (const cite of cites) {
      const key = `${entry.anchorId}:${citationLookupKey(cite)}`;
      if (seen.has(key)) continue;
      seen.add(key);

      const verif: CitationVerification = attachedVerifs.get(citationLookupKey(cite)) ?? {
        citation: { kind: classifyCitationKind(cite), text: cite },
        checks: [],
        words: '',
      };
      const open = isVerificationOpen(verif);
      const negative = hasNegativeVerificationCheck(verif);
      const inOwnInsertion = isCitationInOwnRanges(entry.text, cite, entry.ownRanges);
      const isPassiveBodyCitation = !inOwnInsertion && verif.checks.length === 0;

      const severity: LegalAuditFinding['severity'] = negative
        ? 'error'
        : isPassiveBodyCitation
          ? 'info'
          : open
            ? 'warning'
            : 'info';
      const needsVerification = negative || (!isPassiveBodyCitation && open);
      const description = isPassiveBodyCitation
        ? 'Cytowanie w tekście dokumentu · nie weryfikowano'
        : formatVerificationDisplay(verif);

      findings.push({
        id: `cite_${idx++}`,
        category: 'citations',
        severity,
        ruleId: 'citation',
        title: `Cytowanie prawne: ${cite}`,
        description,
        anchorId: entry.anchorId,
        stableId: entry.stableId,
        locationLabel: entry.locationLabel,
        excerpt: entry.text.slice(0, 140),
        needsVerification,
        citationOrigin: inOwnInsertion ? 'insertion' : 'body',
        verification: verif,
      });
    }
  }

  // 2. Citations inside comments & replies
  for (const comment of model.comments) {
    const attached = new Map<string, CitationVerification>();
    for (const v of comment.verifications ?? []) {
      attached.set(citationLookupKey(v.citation.text), v);
    }
    for (const r of comment.replies) {
      for (const v of r.verifications ?? []) {
        attached.set(citationLookupKey(v.citation.text), v);
      }
    }

    const pool = [
      comment.body,
      ...(comment.legalBasis ?? []),
      ...comment.replies.flatMap((r) => [r.body, ...(r.legalBasis ?? [])]),
    ].join(' ');
    const cites = detectLegalCitations(pool);
    const isOwnComment =
      isOwnAuthor(comment.author, ownAuthors) ||
      comment.replies.some((r) => isOwnAuthor(r.author, ownAuthors));

    for (const cite of cites) {
      const key = `comment:${comment.id}:${citationLookupKey(cite)}`;
      if (seen.has(key)) continue;
      seen.add(key);

      const verif: CitationVerification = attached.get(citationLookupKey(cite)) ?? {
        citation: { kind: classifyCitationKind(cite), text: cite },
        checks: [],
        words: '',
      };
      const open = isVerificationOpen(verif);
      const negative = hasNegativeVerificationCheck(verif);
      const isPassiveForeignComment = !isOwnComment && verif.checks.length === 0;

      const severity: LegalAuditFinding['severity'] = negative
        ? 'error'
        : isPassiveForeignComment
          ? 'info'
          : open
            ? 'warning'
            : 'info';
      const needsVerification = negative || (!isPassiveForeignComment && open);
      const description = isPassiveForeignComment
        ? 'Cytowanie w komentarzu drugiej strony · nie weryfikowano'
        : formatVerificationDisplay(verif);

      findings.push({
        id: `cite_comm_${idx++}`,
        category: 'citations',
        severity,
        ruleId: 'citation',
        title: `Cytowanie w komentarzu: ${cite}`,
        description,
        anchorId: comment.anchorId,
        locationLabel: `Komentarz (${comment.anchorId})`,
        excerpt: comment.body.slice(0, 140),
        needsVerification,
        citationOrigin: 'comment',
        verification: verif,
      });
    }
  }

  return findings;
}

const PLACEHOLDER_BRACKET_INNER_RE =
  /^(?:data|datę|dnia|rok|miesiąc|termin|okres|imię|imie|nazwisko|imię\s+i\s+nazwisko|imie\s+i\s+nazwisko|osoba|pełnomocnik|pelnomocnik|reprezentant|stanowisko|funkcja|tytuł|tytul|nazwa|firma|spółka|spolka|podmiot|strona|zamawiający|zamawiajacy|wykonawca|najemca|wynajmujący|wynajmujacy|zleceniodawca|zleceniobiorca|kupujący|kupujacy|sprzedający|sprzedajacy|klient|kontrahent|dłużnik|dluznik|wierzyciel|powód|powod|pozwany|adres|siedziba|miejscowość|miejscowosc|ulica|kod\s+pocztowy|miasto|krs|nip|regon|pesel|nr|numer|sygn\.?|sygnatura|rachunek|nr\s+konta|numer\s+rachunku|iban|bank|e-?mail|telefon|tel\.?|kwota|kwotę|kwote|wynagrodzenie|cena|czynsz|stawka|procent|liczba|ilość|ilosc|słownie|slownie|waluta|opis|przedmiot|zakres|załącznik|zalacznik|uwagi|uzasadnienie|podpis|pieczęć|pieczec|miejsce|wpisać|wpisac|uzupełnić|uzupelnic|wstawić|wstawic|podać|podac|wybrać|wybrac|wypełnić|wypelnic|do\s+uzupełnienia|do\s+wpisania|opcjonalnie|niepotrzebne\s+skreślić|właściwe\s+zaznaczyć|todo|tbd|xxx?|placeholder|uzupełnij|uzupelnij|dd[./-]mm[./-](?:rrrr|yyyy)|(?:rrrr|yyyy)-mm-dd)(?:[\s:/.,–—-].{0,40})?$/iu;

/** The same for contracts written in English. */
const PLACEHOLDER_BRACKET_INNER_EN_RE =
  /^(?:insert|enter|add|fill\s+in|choose|select|delete\s+as\s+appropriate|full\s+name|first\s+name|last\s+name|name|company|party|client|customer|supplier|contractor|consultant|employer|employee|landlord|tenant|seller|buyer|licensor|licensee|date|day|month|year|term|period|address|city|town|country|state|jurisdiction|postcode|zip(?:\s+code)?|registration|registered|number|no\.?|amount|sum|price|fee|rate|rent|currency|percentage|percent|bank|account|phone|telephone|title|position|description|details|signature|place|schedule|annex|exhibit|optional|to\s+be\s+(?:confirmed|completed|agreed|determined)|tbc|●|•)(?:[\s:/.,’'–—-].{0,40})?$/iu;

const ROMAN_CONTEXT_BEFORE_RE =
  /(?:rozdziału?|działu?|tytułu?|księg[ai]|tomu?|części?|sekcj[ai]|wydział(?:u|em)?|izb[ayęąie])\s+$/iu;

// Roman numerals before Polish court / organ nouns: "XX Wydział Gospodarczy KRS", "XXX Wydział", "XX Izba".
const ROMAN_CONTEXT_AFTER_RE =
  /^\s*(?:w\.|wieku|stulecia|-leci\p{L}*|(?:wydział\p{L}{0,4}|izb[ayęąie]|sąd\p{L}{0,4})(?![\p{L}\d]))/iu;

const PLAIN_URL_RE =
  /\b(?:https?:\/\/[^\s<>„”"()[\]]+|www\.[a-z0-9-]+(?:\.[a-z0-9-]+)+(?::\d+)?(?:\/[^\s<>„”"()[\]]*)?)/gi;

function maskUrls(text: string): string {
  if (!text || (!text.includes('://') && !/www\./i.test(text))) return text;
  return text.replace(PLAIN_URL_RE, (m) => ' '.repeat(m.length));
}

function makeExcerpt(text: string, offset: number, length: number): string {
  const start = Math.max(0, offset - 35);
  const end = Math.min(text.length, offset + length + 45);
  const prefix = start > 0 ? '…' : '';
  const suffix = end < text.length ? '…' : '';
  return `${prefix}${text.slice(start, end).trim()}${suffix}`;
}

const MAX_PLACEHOLDER_HITS_PER_PARAGRAPH = 200;

const PURE_SIGNATURE_LINE_RE = /^[_\u2026.\s-]{5,}$/;
// Two-column signature row: "(1) ........ (2) ........" (class excludes parentheses, so the groups never overlap).
const TWO_COLUMN_SIGNATURE_LINE_RE = /^\s*(?:\(\d\)[_\u2026.\s-]{5,}){2,4}$/;
const SIGNATURE_LABEL_RE =
  /^(?:za\s+|w\s+imieniu\s+|podpis|pieczęć|data\s+i\s+podpis|zamawiając|wykonawc|zleceniodawc|zleceniobiorc|usługodawc|usługobiorc|najemc|wynajmując|kupując|sprzedając|sprzedawc|dostawc|odbiorc|klient|strona|spółk|producent|kontrahent|inwestor|dystrybutor|licencjodawc|licencjobiorc|komitent|agent)/iu;
const MAX_SIGNATURE_LABEL_LENGTH = 120;
const MAX_SIGNATURE_TABLE_LOOKAHEAD = 12;

function isSignatureLineText(trimmed: string): boolean {
  return PURE_SIGNATURE_LINE_RE.test(trimmed) || TWO_COLUMN_SIGNATURE_LINE_RE.test(trimmed);
}

function isSignatureLabelText(trimmed: string): boolean {
  if (trimmed.length > MAX_SIGNATURE_LABEL_LENGTH) return false;
  return SIGNATURE_LABEL_RE.test(trimmed.replace(/^\(\d\)\s{0,3}/, ''));
}

/**
 * A signature line is a pure underscore/dot/dash line (or a two-column "(1) ... (2) ..." row) followed by a
 * party / signature label. Outside tables the label must be within the next two non-empty paragraphs; inside a
 * table, `flattenParagraphs` yields cells in row-major order, so the labels sit in the following cells / row of
 * the SAME table and neighbouring signature lines are skipped. Genuine blanks ("W dniu ____ Strony zawarły…")
 * are never pure lines and are therefore never skipped.
 */
function isSignatureBlockLine(entries: FlatParagraphEntry[], index: number): boolean {
  const self = entries[index];
  if (!isSignatureLineText(self.text.trim())) return false;
  const table = self.table;
  const limit = table ? MAX_SIGNATURE_TABLE_LOOKAHEAD : 2;
  for (let next = index + 1; next < entries.length && next <= index + limit; next += 1) {
    const candidate = entries[next];
    if (table && candidate.table?.tableId !== table.tableId) return false;
    const nextTrimmed = candidate.text.trim();
    if (!nextTrimmed) continue;
    if (isSignatureLineText(nextTrimmed)) continue;
    return isSignatureLabelText(nextTrimmed);
  }
  return false;
}

function auditPlaceholders(entries: FlatParagraphEntry[], polish: boolean): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;

  for (let entryIdx = 0; entryIdx < entries.length; entryIdx += 1) {
    const entry = entries[entryIdx];
    const text = entry.text;
    if (!text.trim()) continue;
    if (isSignatureBlockLine(entries, entryIdx)) continue;
    const masked = maskUrls(text);

    const hits: Array<{ start: number; end: number; token: string }> = [];
    const addHit = (start: number, end: number, token: string) => {
      // Cap per paragraph: the overlap check is O(hits), and a pathological paragraph must not go quadratic.
      if (hits.length >= MAX_PLACEHOLDER_HITS_PER_PARAGRAPH) return;
      if (hits.some((h) => start < h.end && end > h.start)) return;
      hits.push({ start, end, token });
    };

    // 1. Empty / ellipsis / underscore square brackets: [], [ ], […], [...], [___]
    // 2. Named square-bracket placeholders: [data], [imię i nazwisko], [kwota], [do uzupełnienia], etc.
    if (masked.includes('[')) {
      for (const m of masked.matchAll(/\[(?:\s*|…|\.{2,}|_{2,})\]/g)) {
        addHit(m.index!, m.index! + m[0].length, m[0]);
      }
      for (const m of masked.matchAll(/\[([^\[\]\r\n]{1,60})\]/g)) {
        const inner = m[1].trim();
        if (!inner) continue;
        if (/^(?:\^\d+|\d+|w:|przyp\.|tłum\.)/i.test(inner)) continue;
        if (PLACEHOLDER_BRACKET_INNER_RE.test(inner) || (!polish && PLACEHOLDER_BRACKET_INNER_EN_RE.test(inner))) {
          addHit(m.index!, m.index! + m[0].length, m[0]);
        }
      }
    }

    // 3. Mustache / double-chevron placeholders: {{nazwa}}, <<data>>
    if (masked.includes('{{') || masked.includes('<<')) {
      for (const m of masked.matchAll(/\{\{[^}\r\n]{1,60}\}\}|<<[^>\r\n]{1,60}>>/g)) {
        addHit(m.index!, m.index! + m[0].length, m[0]);
      }
    }

    // 4. Underscore blanks (___) and dotted fill-ins (…. / .... / ……)
    if (masked.includes('___') || masked.includes('....') || masked.includes('…')) {
      for (const m of masked.matchAll(/_{3,}|\.{4,}|…\.+|\.+…|…{2,}/g)) {
        addHit(m.index!, m.index! + m[0].length, m[0]);
      }
    }

    // 5. Date format placeholders: dd.mm.rrrr, rrrr-mm-dd
    if (/mm/i.test(masked)) {
      for (const m of masked.matchAll(/\b(?:dd[./-]mm[./-](?:rrrr|yyyy)|(?:rrrr|yyyy)-mm-dd)\b/gi)) {
        addHit(m.index!, m.index! + m[0].length, m[0]);
      }
    }

    // 6. XX / XXX placeholders (guarding Roman numerals such as "XX wieku" or "Rozdział XX")
    if (masked.includes('XX') || masked.includes('xxx')) {
      for (const m of masked.matchAll(/(?<![\p{L}\d])(?:X{2,}|x{3,})(?![\p{L}\d])/gu)) {
        const token = m[0];
        const start = m.index!;
        const end = start + token.length;
        if (token === 'XX' || token === 'XXX') {
          const before = masked.slice(Math.max(0, start - 24), start);
          const after = masked.slice(end, Math.min(masked.length, end + 24));
          if (ROMAN_CONTEXT_BEFORE_RE.test(before) || ROMAN_CONTEXT_AFTER_RE.test(after)) {
            continue;
          }
        }
        addHit(start, end, token);
      }
    }

    // 7. Explicit uppercase template markers (case-sensitive to avoid prose like "do uzupełnienia braków")
    if (
      masked.includes('TODO') ||
      masked.includes('TBD') ||
      masked.includes('FIXME') ||
      masked.includes('DO')
    ) {
      for (const m of masked.matchAll(/\b(?:TODO|TBD|FIXME|DO\s+UZUPEŁNIENIA|DO\s+WPISANIA)\b/g)) {
        addHit(m.index!, m.index! + m[0].length, m[0]);
      }
    }

    if (hits.length === 0) continue;
    hits.sort((a, b) => a.start - b.start);
    const sampleTokens = Array.from(new Set(hits.map((h) => h.token))).slice(0, 4);
    const formattedTokens = sampleTokens.map((t) => `„${t}”`).join(', ');
    const moreSuffix = hits.length > sampleTokens.length ? ` (łącznie ${hits.length})` : '';

    findings.push({
      id: `presend_placeholder_${idx++}`,
      category: 'pre_send',
      severity: 'warning',
      ruleId: 'placeholder',
      title:
        hits.length === 1
          ? `Pozostałe puste pole szablonu: „${hits[0].token}”`
          : `Pozostałe puste pola szablonu (${hits.length}): ${formattedTokens}`,
      description: `W akapicie wykryto niewypełnione oznaczenia wzoru: ${formattedTokens}${moreSuffix}. Uzupełnij dane przed wysłaniem dokumentu.`,
      why: 'Niewypełnione pola szablonu w wysłanym dokumencie mogą prowadzić do niejednoznaczności umowy lub odrzucenia pisma.',
      anchorId: entry.anchorId,
      locationLabel: entry.locationLabel,
      excerpt: makeExcerpt(text, hits[0].start, hits[0].token.length),
    });
  }

  return findings;
}

interface PartyRoleDef {
  id: 'zamawiajacy' | 'wykonawca' | 'zleceniodawca' | 'zleceniobiorca' | 'wynajmujacy' | 'najemca';
  family: 'zamawiajacy_wykonawca' | 'zleceniodawca_zleceniobiorca' | 'wynajmujacy_najemca';
  side: 'giver' | 'taker';
  label: string;
  stem: string;
  capitalizedRe: RegExp;
}

const PARTY_ROLES: PartyRoleDef[] = [
  {
    id: 'zamawiajacy',
    family: 'zamawiajacy_wykonawca',
    side: 'giver',
    label: 'Zamawiający',
    stem: 'zamawiając',
    capitalizedRe: /\bZamawiając\p{L}*\b/gu,
  },
  {
    id: 'wykonawca',
    family: 'zamawiajacy_wykonawca',
    side: 'taker',
    label: 'Wykonawca',
    stem: 'wykonawc',
    capitalizedRe: /\bWykonawc\p{L}*\b/gu,
  },
  {
    id: 'zleceniodawca',
    family: 'zleceniodawca_zleceniobiorca',
    side: 'giver',
    label: 'Zleceniodawca',
    stem: 'zleceniodawc',
    capitalizedRe: /\bZleceniodawc\p{L}*\b/gu,
  },
  {
    id: 'zleceniobiorca',
    family: 'zleceniodawca_zleceniobiorca',
    side: 'taker',
    label: 'Zleceniobiorca',
    stem: 'zleceniobiorc',
    capitalizedRe: /\bZleceniobiorc\p{L}*\b/gu,
  },
  {
    id: 'wynajmujacy',
    family: 'wynajmujacy_najemca',
    side: 'giver',
    label: 'Wynajmujący',
    stem: 'wynajmując',
    capitalizedRe: /\bWynajmując\p{L}*\b/gu,
  },
  {
    id: 'najemca',
    family: 'wynajmujacy_najemca',
    side: 'taker',
    label: 'Najemca',
    stem: 'najemc',
    capitalizedRe: /\bNajemc\p{L}*\b/gu,
  },
];

const ODSTAPIENIE_RE = /\bodstąp(?:ieni[aeu]|ieniem|ieniach|ieniom|ień|ić|ił[ao]?|ią|i)\b/iu;
const KARA_UMOWNA_RE = /\bkar(?:a|y|ę|ą|ze|om|ami|ach)?\s+umown\p{L}*\b/iu;
const ODSZKODOWANIE_RE = /\bodszkodowan(?:ie|ia|iu|iem|iami|iom|iach|ń)\b/iu;
// Supplementary damages beyond a contractual penalty (art. 484 § 1 k.c.). Every gap is bounded and every `\p{L}`
// tail is capped, so matching stays linear even on very long letter runs.
const DAMAGES_WORD = String.raw`odszkodowan\p{L}{0,8}`;
const SUPPLEMENT_QUALIFIER = String.raw`(?:uzupełniając\p{L}{0,8}|przewyższ\p{L}{0,10}|przenosząc\p{L}{0,8}|przekraczając\p{L}{0,8}|ponad\s{1,3}(?:wysokość|kwotę|zastrzeżon\p{L}{0,8})\s{1,3}kar\p{L}{0,8})`;
const SUPPLEMENTARY_DAMAGES_RE = new RegExp(
  [
    // "odszkodowanie uzupełniające"
    String.raw`\b${DAMAGES_WORD}\s{1,3}${SUPPLEMENT_QUALIFIER}`,
    // "uzupełniające / przewyższające ... odszkodowanie"
    String.raw`\b${SUPPLEMENT_QUALIFIER}[^.?!;]{0,60}\b${DAMAGES_WORD}`,
    // "odszkodowania ... przewyższała wysokość kary" (art. 484 § 1 k.c. wording)
    String.raw`\b${DAMAGES_WORD}[^.?!;]{0,120}\b${SUPPLEMENT_QUALIFIER}`,
    // "kara nie ogranicza / nie wyłącza możliwości dochodzenia odszkodowania"
    String.raw`\bnie\s{1,3}(?:ogranicza|wyłącza|wyklucza|narusza)\p{L}{0,4}[^.?!;]{0,100}\b${DAMAGES_WORD}`,
    // "odszkodowania ... na zasadach ogólnych" and "na zasadach ogólnych ... odszkodowania"
    String.raw`\b${DAMAGES_WORD}[^.?!;]{0,120}\bna\s{1,3}zasadach\s{1,3}ogólnych`,
    String.raw`\bna\s{1,3}zasadach\s{1,3}ogólnych[^.?!;]{0,120}\b${DAMAGES_WORD}`,
  ].join('|'),
  'iu'
);
const MONETARY_PENALTY_RE =
  /\bkar\p{L}*\s+umown\p{L}*[^.?!;]{0,80}\b(?:opóźnieni\p{L}*|zwło(?:k|c)\p{L}*)\s+w\s+(?:zapłacie|płatności|uregulowaniu|przekazaniu\s+(?:środków|kwoty|wynagrodzenia))|\b(?:opóźnieni\p{L}*|zwło(?:k|c)\p{L}*)\s+w\s+(?:zapłacie|płatności|uregulowaniu)[^.?!;]{0,80}\bkar\p{L}*\s+umown\p{L}*\b/iu;

function matchPartyRole(term: string): PartyRoleDef | undefined {
  const lower = term.trim().toLowerCase();
  return PARTY_ROLES.find((role) => lower.startsWith(role.stem));
}

function auditConfusablePairs(entries: FlatParagraphEntry[]): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;

  // 1. Collect explicitly defined party roles from preamble / definition clauses
  const definedRoles = new Map<
    PartyRoleDef['id'],
    { role: PartyRoleDef; anchorId: string; locationLabel: string; count: number }
  >();
  const roleDefPatterns: RegExp[] = [
    /(?:zwan\p{L}{0,4}\s{1,4}dalej|dalej(?:\s{1,4}jako:?)?)\s{1,4}[„"«]([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,40})[”"»]/gu,
    /\(\s{0,4}(?:dalej:?\s{0,4})?[„"«]([A-ZĄĆĘŁŃÓŚŹŻ][\p{L}\s-]{2,40})[”"»]\s{0,4}\)/gu,
  ];

  for (const entry of entries) {
    if (!/[„"«]/.test(entry.text)) continue;
    for (const rx of roleDefPatterns) {
      rx.lastIndex = 0;
      let m: RegExpExecArray | null;
      while ((m = rx.exec(entry.text)) !== null) {
        const role = matchPartyRole(m[1]);
        if (!role) continue;
        const existing = definedRoles.get(role.id);
        if (existing) {
          existing.count += 1;
        } else {
          definedRoles.set(role.id, {
            role,
            anchorId: entry.anchorId,
            locationLabel: entry.locationLabel,
            count: 1,
          });
        }
      }
    }
  }

  // 1a. Duplicate party role definition (e.g. both parties defined as „Najemca”)
  for (const def of definedRoles.values()) {
    if (def.count > 1) {
      findings.push({
        id: `presend_pair_${idx++}`,
        category: 'pre_send',
        severity: 'warning',
        ruleId: 'confusable_pair',
        title: `Do sprawdzenia: wielokrotnie zdefiniowana rola strony „${def.role.label}”`,
        description: `Rola „${def.role.label}” została zdefiniowana ${def.count} razy. Sprawdź, czy jedna ze stron nie powinna otrzymać przeciwnej roli w parze.`,
        why: 'Przypisanie tej samej roli obu stronom (np. Najemca zamiast Wynajmujący) czyni obowiązki w umowie sprzecznymi.',
        anchorId: def.anchorId,
        locationLabel: def.locationLabel,
        excerpt: `Definicja roli „${def.role.label}” powtórzona ${def.count} razy`,
      });
    }
  }

  // 1b. Conflicting role families defined together in the preamble
  const definedFamilies = new Set(Array.from(definedRoles.values()).map((d) => d.role.family));
  if (definedFamilies.size > 1) {
    const list = Array.from(definedRoles.values());
    const names = list.map((d) => `„${d.role.label}”`).join(', ');
    findings.push({
      id: `presend_pair_${idx++}`,
      category: 'pre_send',
      severity: 'warning',
      ruleId: 'confusable_pair',
      title: `Do sprawdzenia: pomieszane pary ról stron w definicjach (${names})`,
      description: `W definicjach stron połączono role z różnych typów umów: ${names}. Zweryfikuj spójność oznaczeń stron.`,
      why: 'Łączenie ról z różnych wzorów umów (np. Wynajmujący i Zleceniodawca) utrudnia wykładnię obowiązków stron.',
      anchorId: list[1].anchorId,
      locationLabel: list[1].locationLabel,
      excerpt: `Zdefiniowane role: ${names}`,
    });
  }

  // 1c. Undefined party role from another family used when party roles are defined
  if (definedRoles.size > 0) {
    const reportedForeignRoles = new Set<string>();
    const definedBySide = new Map<PartyRoleDef['side'], PartyRoleDef>();
    for (const def of definedRoles.values()) {
      if (!definedBySide.has(def.role.side)) definedBySide.set(def.role.side, def.role);
    }
    const definedSummary = Array.from(definedRoles.values())
      .map((d) => `„${d.role.label}”`)
      .join(' / ');

    for (const entry of entries) {
      for (const role of PARTY_ROLES) {
        if (definedRoles.has(role.id) || reportedForeignRoles.has(role.id)) continue;
        role.capitalizedRe.lastIndex = 0;
        const m = role.capitalizedRe.exec(entry.text);
        if (!m) continue;

        reportedForeignRoles.add(role.id);
        const matchingSideDef = definedBySide.get(role.side);
        const targetHint = matchingSideDef
          ? `zdefiniowanej strony „${matchingSideDef.label}”`
          : `zdefiniowanych stron (${definedSummary})`;

        findings.push({
          id: `presend_pair_${idx++}`,
          category: 'pre_send',
          severity: 'warning',
          ruleId: 'confusable_pair',
          title: `Do sprawdzenia: niespójna rola strony („${m[0]}” wobec ${targetHint})`,
          description: `W treści użyto określenia „${m[0]}”, choć w umowie zdefiniowano role ${definedSummary}. Sprawdź, czy klauzula nie została skopiowana z innego wzoru.`,
          why: 'Używanie obcej nazwy strony (np. Zleceniodawca zamiast Zamawiający) może wywołać spór co do tego, na kim ciąży dany obowiązek.',
          anchorId: entry.anchorId,
          locationLabel: entry.locationLabel,
          excerpt: makeExcerpt(entry.text, m.index, m[0].length),
        });
      }
    }
  }

  // 1d. Intra-pair role inversion & self-directed obligations (najemca/wynajmujący, zleceniodawca/zleceniobiorca, zamawiający/wykonawca)
  const invertedRules: Array<{
    re: RegExp;
    excludeRe?: RegExp;
    title: string;
    description: string;
    why: string;
  }> = [
    {
      re: /\bWynajmując\p{L}*\b[^.?!;]{0,60}\b(?:zapłaci|płaci|uiszcza|uiści|zobowiązuje\s+się\s+(?:do\s+)?(?:zapłaty|uiszczania))\b[^.?!;]{0,50}\bczynsz\p{L}*\b/iu,
      excludeRe: /\b(?:nie\s+(?:płaci|uiszcza)|zwrot\p{L}*\s+czynsz|otrzymuje)\b/iu,
      title: 'Do sprawdzenia: możliwa zamiana ról „Wynajmujący” / „Najemca” (zapłata czynszu)',
      description: 'Zapis wskazuje, że to Wynajmujący płaci czynsz. W umowie najmu (art. 659 k.c.) czynsz płaci Najemca, a Wynajmujący oddaje rzecz do używania.',
      why: 'Pomylenie pary Wynajmujący / Najemca odwraca główne świadczenie umowy najmu.',
    },
    {
      re: /\bNajemc\p{L}*\b[^.?!;]{0,40}\b(?:oddaje|przekazuje)\b[^.?!;]{0,40}\b(?:do\s+używania|w\s+najem)\b/iu,
      excludeRe: /\b(?:podnajem|podnajm|zwrot|zwraca|po\s+zakończeniu|z\s+powrotem)\b/iu,
      title: 'Do sprawdzenia: możliwa zamiana ról „Najemca” / „Wynajmujący” (oddanie do używania)',
      description: 'Zapis wskazuje, że to Najemca oddaje przedmiot w najem / do używania. Sprawdź, czy nie chodzi o Wynajmującego (chyba że klauzula dotyczy podnajmu).',
      why: 'Pomylenie pary Najemca / Wynajmujący odwraca obowiązek wydania przedmiotu najmu.',
    },
    {
      re: /\bWykonawc\p{L}*\b[^.?!;]{0,40}\b(?:zapłaci|wypłaci)\b[^.?!;]{0,30}\bZamawiając\p{L}*\b[^.?!;]{0,40}\bwynagrodzeni\p{L}*\b/iu,
      excludeRe: /\b(?:zwrot|zwróci|kara\s+umown|karę\s+umown)\b/iu,
      title: 'Do sprawdzenia: możliwa zamiana ról „Wykonawca” / „Zamawiający” (zapłata wynagrodzenia)',
      description: 'Zapis wskazuje, że Wykonawca wypłaca Zamawiającemu wynagrodzenie. Sprawdź kierunek świadczenia.',
      why: 'Odwrotne wpisanie ról Wykonawca / Zamawiający przypisuje obowiązek zapłaty niewłaściwej stronie.',
    },
    {
      re: /\bZleceniobiorc\p{L}*\b[^.?!;]{0,40}\b(?:zapłaci|wypłaci)\b[^.?!;]{0,30}\bZleceniodawc\p{L}*\b[^.?!;]{0,40}\bwynagrodzeni\p{L}*\b/iu,
      excludeRe: /\b(?:zwrot|zwróci|kara\s+umown|karę\s+umown)\b/iu,
      title: 'Do sprawdzenia: możliwa zamiana ról „Zleceniobiorca” / „Zleceniodawca” (zapłata wynagrodzenia)',
      description: 'Zapis wskazuje, że Zleceniobiorca wypłaca Zleceniodawcy wynagrodzenie. Sprawdź kierunek świadczenia.',
      why: 'Odwrotne wpisanie ról Zleceniobiorca / Zleceniodawca przypisuje obowiązek zapłaty niewłaściwej stronie.',
    },
  ];

  const selfDirectedRe =
    /\b(Zamawiając|Wykonawc|Zleceniodawc|Zleceniobiorc|Wynajmując|Najemc)\p{L}*\b[^.?!;]{0,40}\b(?:zapłaci|wypłaci|przekaże|wyda|dostarczy|zwróci)\b[^.?!;]{0,20}\b\1\p{L}*\b/iu;

  const ANY_PARTY_ROLE_RE = /\b(?:Zamawiając|Wykonawc|Zleceniodawc|Zleceniobiorc|Wynajmując|Najemc)/iu;

  for (const entry of entries) {
    if (!ANY_PARTY_ROLE_RE.test(entry.text)) continue;
    const sentences = entry.text.split(/(?<=[.?!;])\s+/);
    let offset = 0;
    for (const sentence of sentences) {
      for (const rule of invertedRules) {
        const m = rule.re.exec(sentence);
        if (m && (!rule.excludeRe || !rule.excludeRe.test(sentence))) {
          findings.push({
            id: `presend_pair_${idx++}`,
            category: 'pre_send',
            severity: 'warning',
            ruleId: 'confusable_pair',
            title: rule.title,
            description: rule.description,
            why: rule.why,
            anchorId: entry.anchorId,
            locationLabel: entry.locationLabel,
            excerpt: makeExcerpt(entry.text, offset + m.index, m[0].length),
          });
        }
      }

      const selfMatch = selfDirectedRe.exec(sentence);
      if (selfMatch) {
        findings.push({
          id: `presend_pair_${idx++}`,
          category: 'pre_send',
          severity: 'warning',
          ruleId: 'confusable_pair',
          title: `Do sprawdzenia: ta sama rola po obu stronach świadczenia („${selfMatch[0].split(/\s+/)[0]}”)`,
          description: `W jednym zdaniu ta sama strona występuje jako zobowiązany i uprawniony. Sprawdź, czy nie zamieniono nazw stron w parze.`,
          why: 'Błąd „kopiuj–wklej” powodujący, że strona ma spełnić świadczenie na własną rzecz, czyni postanowienie bezskutecznym.',
          anchorId: entry.anchorId,
          locationLabel: entry.locationLabel,
          excerpt: makeExcerpt(entry.text, offset + selfMatch.index, selfMatch[0].length),
        });
      }

      offset += sentence.length + 1;
    }
  }

  // 2. Confusable pair: odstąpienie combined with notice period in the same sentence (real ex tunc vs ex nunc contradiction).
  // Deliberately avoids flagging whole contracts or sentences that merely enumerate "odstąpienie lub wypowiedzenie".
  const NOTICE_PERIOD_RE = /\b(?:okres(?:em|u|ie|y)?\s+wypowiedzenia|za\s+(?:\d+[-\s]?(?:dniowym|tygodniowym|miesięcznym)\s+)?wypowiedzeniem|z\s+zachowaniem\s+[^.?!;]{0,30}\bwypowiedzenia)\b/iu;

  for (const entry of entries) {
    if (!ODSTAPIENIE_RE.test(entry.text)) continue;
    const sentences = entry.text.split(/(?<=[.?!;])\s+/);
    let offset = 0;
    for (const sentence of sentences) {
      const mOdst = ODSTAPIENIE_RE.exec(sentence);
      const mNotice = NOTICE_PERIOD_RE.exec(sentence);
      if (mOdst && mNotice) {
        findings.push({
          id: `presend_pair_${idx++}`,
          category: 'pre_send',
          severity: 'warning',
          ruleId: 'confusable_pair',
          title: 'Do sprawdzenia: „odstąpienie” połączone z okresem wypowiedzenia',
          description:
            'W jednym zdaniu połączono odstąpienie od umowy z okresem wypowiedzenia. Odstąpienie działa co do zasady ze skutkiem wstecznym (ex tunc) i nie ma okresu wypowiedzenia — zweryfikuj właściwy tryb zakończenia umowy.',
          why: 'Odstąpienie od umowy i jej wypowiedzenie wywołują odmienne skutki prawne i podatkowe (zwrot świadczeń vs zakończenie na przyszłość).',
          anchorId: entry.anchorId,
          stableId: entry.stableId,
          locationLabel: entry.locationLabel,
          excerpt: makeExcerpt(entry.text, offset + Math.min(mOdst.index, mNotice.index), Math.max(mOdst[0].length, mNotice[0].length)),
        });
        break;
      }
      offset += sentence.length + 1;
    }
  }

  // 3. Confusable pair: kara umowna / odszkodowanie
  for (const entry of entries) {
    if (!/kar/i.test(entry.text)) continue;
    const monetaryMatch = MONETARY_PENALTY_RE.exec(entry.text);
    if (monetaryMatch) {
      findings.push({
        id: `presend_pair_${idx++}`,
        category: 'pre_send',
        severity: 'warning',
        ruleId: 'confusable_pair',
        title: 'Do sprawdzenia: kara umowna przy zobowiązaniu pieniężnym',
        description: 'W akapicie połączono karę umowną z opóźnieniem lub zwłoką w zapłacie. Zgodnie z art. 483 § 1 k.c. karę umowną można zastrzec wyłącznie za zobowiązanie niepieniężne.',
        why: 'Kara umowna za opóźnienie w płatności pieniężnej jest nieważna; dla świadczeń pieniężnych właściwe są odsetki.',
        anchorId: entry.anchorId,
        locationLabel: entry.locationLabel,
        excerpt: makeExcerpt(entry.text, monetaryMatch.index, monetaryMatch[0].length),
      });
    }

    const mKara = KARA_UMOWNA_RE.exec(entry.text);
    const mOdsz = ODSZKODOWANIE_RE.exec(entry.text);
    if (mKara && mOdsz && !SUPPLEMENTARY_DAMAGES_RE.test(entry.text)) {
      findings.push({
        id: `presend_pair_${idx++}`,
        category: 'pre_send',
        severity: 'warning',
        ruleId: 'confusable_pair',
        title: 'Do sprawdzenia: „kara umowna” i „odszkodowanie” w tym samym akapicie',
        description: 'W akapicie występują obok siebie „kara umowna” i „odszkodowanie” bez typowego zastrzeżenia odszkodowania uzupełniającego (art. 484 § 1 k.c.). Sprawdź, czy pojęcia nie zostały użyte zamiennie.',
        why: 'Kara umowna przysługuje bez wykazywania wysokości szkody, natomiast odszkodowanie na zasadach ogólnych wymaga jej udowodnienia; ich pomieszanie osłabia egzekwowalność roszczenia.',
        anchorId: entry.anchorId,
        locationLabel: entry.locationLabel,
        excerpt: makeExcerpt(entry.text, Math.min(mKara.index, mOdsz.index), Math.max(mKara[0].length, mOdsz[0].length)),
      });
    }
  }

  return findings;
}

function auditTypography(
  entries: FlatParagraphEntry[],
  mode: WorkMode,
  options: LegalAuditOptions | undefined,
  polish: boolean,
): { findings: LegalAuditFinding[]; reviewSuppressed: number } {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;
  let reviewSuppressed = 0;
  const ownOnly = mode === 'review';

  for (const entry of entries) {
    const text = entry.text;
    if (!text.trim()) continue;
    const masked = maskUrls(text);

    // 1. Straight double quotes "..." instead of „...”
    const rawQuoteMatches = polish && masked.includes('"') ? [...masked.matchAll(/"[^"\r\n]*\p{L}[^"\r\n]*"/gu)] : [];
    const quoteMatches = ownOnly
      ? rawQuoteMatches.filter((m) => isOffsetInOwnRanges(m.index!, m[0].length, entry.ownRanges))
      : rawQuoteMatches;
    if (ownOnly && rawQuoteMatches.length > 0 && quoteMatches.length === 0) {
      reviewSuppressed += 1;
    }
    if (quoteMatches.length > 0) {
      const sample = quoteMatches
        .slice(0, 3)
        .map((m) => m[0])
        .join(', ');
      findings.push({
        id: `presend_typo_quotes_${idx++}`,
        category: 'pre_send',
        severity: 'info',
        ruleId: 'typography_quotes',
        title:
          quoteMatches.length === 1
            ? `Cudzysłowy proste zamiast polskich: ${quoteMatches[0][0]}`
            : `Cudzysłowy proste zamiast polskich (${quoteMatches.length})`,
        description: `Wykryto cudzysłowy proste ("…") zamiast polskich cudzysłowów drukarskich („…”): ${sample}.`,
        why: 'W polskiej typografii prawnej stosuje się cudzysłowy dolny i górny („…”), a nie znaki maszynowe ("…").',
        anchorId: entry.anchorId,
        stableId: entry.stableId,
        locationLabel: entry.locationLabel,
        excerpt: makeExcerpt(text, quoteMatches[0].index!, quoteMatches[0][0].length),
      });
    }

    // 2. Hyphen instead of en-dash between spaces or in ranges (excluding postal codes, NIP, ISO dates, hyphenated words)
    const rawDashHits: Array<{ start: number; token: string }> = [];
    const dashStarts = new Set<number>();
    const addDashHit = (start: number, token: string) => {
      for (let d = -2; d <= 2; d += 1) if (dashStarts.has(start + d)) return;
      dashStarts.add(start);
      rawDashHits.push({ start, token });
    };

    if (polish && masked.includes('-')) {
      for (const m of masked.matchAll(/(?<=\S)[ \u00A0]-[ \u00A0](?=\S)/g)) {
        addDashHit(m.index!, ' - ');
      }
      for (const m of masked.matchAll(/(?<![\d:-])\d{1,2}:\d{2}-\d{1,2}:\d{2}(?![\d:-])/g)) {
        addDashHit(m.index!, m[0]);
      }
      for (const m of masked.matchAll(/(?<![\p{L}\d/-])(\d{1,4})-(\d{1,4})(?![\p{L}\d/-])/gu)) {
        const a = m[1];
        const b = m[2];
        // Exclude Polish postal codes (00-001) and zero-padded codes (01-05)
        if (a.length === 2 && b.length === 3) continue;
        if (a.length >= 2 && a.startsWith('0')) continue;
        if (Number(a) >= Number(b)) continue;
        addDashHit(m.index!, m[0]);
      }
      for (const m of masked.matchAll(/(?:§|art\.|ust\.|pkt)\s*(\d+[a-z]?-\d+[a-z]?)\b/gi)) {
        addDashHit(m.index!, m[0]);
      }
    }

    const dashHits = ownOnly
      ? rawDashHits.filter((h) => isOffsetInOwnRanges(h.start, h.token.length, entry.ownRanges))
      : rawDashHits;
    if (ownOnly && rawDashHits.length > 0 && dashHits.length === 0) {
      reviewSuppressed += 1;
    }

    if (dashHits.length > 0) {
      dashHits.sort((a, b) => a.start - b.start);
      const sample = dashHits
        .slice(0, 3)
        .map((h) => `„${h.token.trim() || '-'}”`)
        .join(', ');
      findings.push({
        id: `presend_typo_dash_${idx++}`,
        category: 'pre_send',
        severity: 'info',
        ruleId: 'typography_dash',
        title:
          dashHits.length === 1
            ? `Łącznik (-) zamiast półpauzy (–): ${dashHits[0].token.trim() === '-' ? 'między spacjami' : dashHits[0].token}`
            : `Łącznik (-) zamiast półpauzy (–) (${dashHits.length} miejsc)`,
        description: `Wykryto łącznik (-) między spacjami lub w zakresie liczbowym/czasowym (${sample}). W języku polskim w tych miejscach stosuje się półpauzę (–).`,
        why: 'Półpauza (–) odróżnia wtrącenia i zakresy (np. 7–14 dni, 8:00–16:00) od łącznika w wyrazach złożonych.',
        anchorId: entry.anchorId,
        stableId: entry.stableId,
        locationLabel: entry.locationLabel,
        excerpt: makeExcerpt(text, dashHits[0].start, dashHits[0].token.length),
      });
    }

    // 3. Double spaces between words
    const rawDoubleSpaces = masked.includes('  ') ? [...masked.matchAll(/(?<=\S) {2,}(?=\S)/g)] : [];
    const doubleSpaces = ownOnly
      ? rawDoubleSpaces.filter((m) => isOffsetInOwnRanges(m.index!, m[0].length, entry.ownRanges))
      : rawDoubleSpaces;
    if (ownOnly && rawDoubleSpaces.length > 0 && doubleSpaces.length === 0) {
      reviewSuppressed += 1;
    }
    if (doubleSpaces.length > 0) {
      findings.push({
        id: `presend_typo_space_${idx++}`,
        category: 'pre_send',
        severity: 'info',
        ruleId: 'typography_double_space',
        title:
          doubleSpaces.length === 1
            ? 'Podwójna spacja w akapicie'
            : `Podwójne spacje w akapicie (${doubleSpaces.length})`,
        description: `W akapicie wykryto wielokrotne spacje między wyrazami (${doubleSpaces.length}). Usuń nadmiarowe odstępy przed wysłaniem lub eksportem do PDF.`,
        why: 'Podwójne spacje tworzą widoczne luki w wyjustowanym tekście umowy lub pisma procesowego.',
        anchorId: entry.anchorId,
        stableId: entry.stableId,
        locationLabel: entry.locationLabel,
        excerpt: makeExcerpt(text, doubleSpaces[0].index!, doubleSpaces[0][0].length),
      });
    }

    // 4. Opt-in grouped check: missing NBSP after single-letter conjunctions/prepositions (a, i, o, u, w, z)
    if (polish && options?.includeOrphanSpaces) {
      const rawOrphanHits: Array<{ start: number; letter: string }> = [];
      for (const m of masked.matchAll(/(?<=^|[\s(„«])([aiouwzAIOUWZ]) (?=\S)/gu)) {
        const start = m.index!;
        const before = masked.slice(Math.max(0, start - 8), start);
        if (/(?:lit\.|pkt)\s+$/i.test(before)) continue;
        rawOrphanHits.push({ start, letter: m[1] });
      }
      const orphanHits = ownOnly
        ? rawOrphanHits.filter((h) => isOffsetInOwnRanges(h.start, 2, entry.ownRanges))
        : rawOrphanHits;
      if (ownOnly && rawOrphanHits.length > 0 && orphanHits.length === 0) {
        reviewSuppressed += 1;
      }
      if (orphanHits.length > 0) {
        const sample = orphanHits
          .slice(0, 4)
          .map((h) => `„${h.letter} ”`)
          .join(', ');
        findings.push({
          id: `presend_typo_orphans_${idx++}`,
          category: 'pre_send',
          severity: 'info',
          ruleId: 'typography_orphans',
          title: `Brak twardych spacji po jednoliterowych wyrazach (${orphanHits.length})`,
          description: `W akapicie po jednoliterowych spójnikach lub przyimkach (a, i, o, u, w, z) użyto zwykłej spacji zamiast twardej spacji: ${sample}${orphanHits.length > 4 ? '…' : ''}.`,
          why: 'Zwykła spacja po jednoliterowym spójniku lub przyimku może zostawić samotną literę na końcu wiersza na wydruku lub w PDF.',
          anchorId: entry.anchorId,
          stableId: entry.stableId,
          locationLabel: entry.locationLabel,
          excerpt: makeExcerpt(text, orphanHits[0].start, 2),
        });
      }
    }
  }

  return { findings, reviewSuppressed };
}

function auditHyperlinksAndUrls(entries: FlatParagraphEntry[]): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;

  for (const entry of entries) {
    const plainChunks: string[] = [];
    const flushPlainUrls = () => {
      if (plainChunks.length === 0) return;
      const chunkText = plainChunks.join('');
      plainChunks.length = 0;
      if (!chunkText.includes('://') && !/www\./i.test(chunkText)) return;

      const urls: Array<{ url: string; index: number }> = [];
      for (const m of chunkText.matchAll(PLAIN_URL_RE)) {
        const cleaned = m[0].replace(/[.,;:!?)\]]+$/, '');
        if (cleaned.length >= 7) {
          urls.push({ url: cleaned, index: m.index! });
        }
      }
      if (urls.length === 0) return;

      const uniqueUrls = Array.from(new Set(urls.map((u) => u.url)));
      const sample = uniqueUrls.slice(0, 3).join(', ');
      findings.push({
        id: `presend_plain_url_${idx++}`,
        category: 'pre_send',
        severity: 'info',
        ruleId: 'plain_url',
        title:
          uniqueUrls.length === 1
            ? `Adres URL jako zwykły tekst: ${uniqueUrls[0]}`
            : `Adresy URL jako zwykły tekst (${uniqueUrls.length})`,
        description: `W akapicie wykryto niepodlinkowany adres internetowy: ${sample}. Sprawdź poprawność adresu oraz czy przed wysłaniem lub złożeniem do sądu powinien być aktywnym łączem czy zwykłym tekstem.`,
        why: 'Zwykły tekst z adresem URL bywa ucięty lub nieklikalny po eksporcie do PDF, a w pismach procesowych warto świadomie zdecydować o formie odnośnika.',
        anchorId: entry.anchorId,
        locationLabel: entry.locationLabel,
        excerpt: makeExcerpt(chunkText, urls[0].index, urls[0].url.length),
      });
    };

    for (const seg of entry.paragraph.segments) {
      if (seg.type === 'del') continue;

      const isHyperlinkField =
        seg.rawInlineKind === 'field' && Boolean(seg.rawInlineXml && /\bHYPERLINK\b/i.test(seg.rawInlineXml));
      const isHyperlink = seg.rawInlineKind === 'hyperlink' || isHyperlinkField;

      if (!isHyperlink) {
        plainChunks.push(seg.text);
        continue;
      }

      flushPlainUrls();

      let issue = seg.hyperlinkIssue;
      let detail = seg.hyperlinkDetail;
      if (!issue && seg.rawInlineKind === 'hyperlink' && seg.rawInlineXml) {
        const openTag = seg.rawInlineXml.match(/<w:hyperlink\b[^>]*>/)?.[0] ?? '';
        if (!/\br:id\s*=/.test(openTag) && !/\bw:anchor\s*=/.test(openTag)) {
          issue = 'no_target';
        }
      }

      if (!issue) continue;

      const label = seg.text.trim() || '(bez tekstu)';
      if (issue === 'missing_rel') {
        findings.push({
          id: `presend_link_${idx++}`,
          category: 'pre_send',
          severity: 'info',
          ruleId: 'hyperlink_broken',
          title: `Uszkodzone hiperłącze: „${label}”`,
          description: `Hiperłącze „${label}” odwołuje się do brakującej relacji („${detail ?? ''}”) w pakiecie dokumentu i nie otworzy żadnego adresu.`,
          why: 'Uszkodzone hiperłącza nie działają u odbiorcy ani w sądzie i mogą sprawiać wrażenie niekompletnego dokumentu.',
          anchorId: entry.anchorId,
          locationLabel: entry.locationLabel,
          excerpt: entry.text.slice(0, 140),
        });
      } else if (issue === 'missing_anchor') {
        findings.push({
          id: `presend_link_${idx++}`,
          category: 'pre_send',
          severity: 'info',
          ruleId: 'hyperlink_broken',
          title: `Uszkodzone hiperłącze wewnętrzne: „${label}”`,
          description: `Hiperłącze wewnętrzne „${label}” wskazuje nieistniejącą zakładkę „${detail ?? ''}” w dokumencie.`,
          why: 'Odesłanie do usuniętej zakładki nie przenosi czytelnika we właściwe miejsce umowy lub pisma.',
          anchorId: entry.anchorId,
          locationLabel: entry.locationLabel,
          excerpt: entry.text.slice(0, 140),
        });
      } else if (issue === 'local_file') {
        findings.push({
          id: `presend_link_${idx++}`,
          category: 'pre_send',
          severity: 'warning',
          ruleId: 'hyperlink_broken',
          title: `Hiperłącze do pliku lokalnego: „${label}”`,
          description: `Hiperłącze „${label}” wskazuje lokalną ścieżkę na dysku (${detail ?? seg.hyperlinkTarget ?? ''}), która nie będzie działać poza komputerem autora.`,
          why: 'Link do pliku lokalnego jest nieczynny dla klienta i sądu, a dodatkowo może ujawnić wewnętrzne nazwy katalogów kancelarii.',
          anchorId: entry.anchorId,
          stableId: entry.stableId,
          locationLabel: entry.locationLabel,
          excerpt: entry.text.slice(0, 140),
        });
      } else if (issue === 'invalid_url') {
        findings.push({
          id: `presend_link_${idx++}`,
          category: 'pre_send',
          severity: 'info',
          ruleId: 'hyperlink_broken',
          title: `Nieprawidłowy adres hiperłącza: „${label}”`,
          description: `Hiperłącze „${label}” ma niepoprawny adres docelowy (${detail ?? seg.hyperlinkTarget ?? ''}).`,
          why: 'Błędnie zapisany adres hiperłącza nie otworzy się u odbiorcy ani po eksporcie do PDF.',
          anchorId: entry.anchorId,
          locationLabel: entry.locationLabel,
          excerpt: entry.text.slice(0, 140),
        });
      } else {
        findings.push({
          id: `presend_link_${idx++}`,
          category: 'pre_send',
          severity: 'info',
          ruleId: 'hyperlink_inactive',
          title: `Nieaktywne hiperłącze: „${label}”`,
          description: `Hiperłącze „${label}” nie posiada adresu docelowego ani zakładki i pozostaje nieaktywne.`,
          why: 'Puste hiperłącze wygląda jak aktywny odnośnik, ale po kliknięciu nie prowadzi do żadnego źródła.',
          anchorId: entry.anchorId,
          locationLabel: entry.locationLabel,
          excerpt: entry.text.slice(0, 140),
        });
      }
    }

    flushPlainUrls();
  }

  return findings;
}

const EMOJI_RE = /\p{Extended_Pictographic}(?:\uFE0F|\u200D\p{Extended_Pictographic})*/gu;
const ALLOWED_LEGAL_PICTOGRAPHS = new Set(['©', '®', '™', '©\uFE0F', '®\uFE0F', '™\uFE0F']);

function auditEmojis(entries: FlatParagraphEntry[]): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;

  for (const entry of entries) {
    const text = entry.text;
    if (!text) continue;
    const hits: Array<{ start: number; token: string }> = [];
    for (const m of text.matchAll(EMOJI_RE)) {
      const token = m[0];
      if (ALLOWED_LEGAL_PICTOGRAPHS.has(token)) continue;
      hits.push({ start: m.index ?? 0, token });
    }
    if (hits.length === 0) continue;

    const sample = Array.from(new Set(hits.map((h) => h.token))).slice(0, 4).join(' ');
    findings.push({
      id: `presend_emoji_${idx++}`,
      category: 'pre_send',
      severity: 'warning',
      ruleId: 'emoji',
      title:
        hits.length === 1
          ? `Wykryto znak emoji w treści dokumentu (${sample})`
          : `Wykryto znaki emoji w treści dokumentu (${hits.length}: ${sample})`,
      description: 'Znaki emoji nie powinny pojawiać się w wychodzących umowach ani pismach prawnych — usuń je przed wysłaniem.',
      why: 'Przypadkowo wklejone ikony emoji obniżają formalny ton dokumentu prawnego i mogą nieprawidłowo renderować się w wydruku PDF.',
      anchorId: entry.anchorId,
      locationLabel: entry.locationLabel,
      excerpt: makeExcerpt(text, hits[0].start, hits[0].token.length),
    });
  }

  return findings;
}

const BIDI_CONTROL_RE = /[\u202A-\u202E\u2066-\u2069]/gu;

function auditBidiControls(entries: FlatParagraphEntry[]): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;

  for (const entry of entries) {
    const text = entry.text;
    if (!text) continue;
    const hits: Array<{ start: number; code: string }> = [];
    for (const m of text.matchAll(BIDI_CONTROL_RE)) {
      const ch = m[0];
      const code = `U+${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}`;
      hits.push({ start: m.index ?? 0, code });
    }
    if (hits.length === 0) continue;

    const codes = Array.from(new Set(hits.map((h) => h.code))).slice(0, 4).join(', ');
    findings.push({
      id: `presend_bidi_${idx++}`,
      category: 'pre_send',
      severity: 'warning',
      ruleId: 'bidi_control',
      title:
        hits.length === 1
          ? `Wykryto ukryty znak sterujący kierunkiem tekstu (${codes})`
          : `Wykryto ukryte znaki sterujące kierunkiem tekstu (${hits.length}: ${codes})`,
      description:
        'Akapit zawiera niewidoczny znak sterujący kierunkiem zapisu Unicode (bidi override/isolate), który może sprawiać, że tekst wygląda inaczej niż jego faktyczna zawartość. Sprawdź ten fragment i usuń ukryte znaki przed wysłaniem.',
      why: 'Znaki sterujące kierunkiem (np. U+202E, tzw. Trojan-Source) potrafią odwrócić kolejność liter i cyfr wyłącznie wizualnie, ukrywając faktyczną treść klauzuli lub kwoty.',
      anchorId: entry.anchorId,
      locationLabel: entry.locationLabel,
      excerpt: makeExcerpt(text, hits[0].start, 1),
    });
  }

  return findings;
}

/** Zero width space, non-joiner, joiner, word joiner and the byte order mark (U+FEFF) used as a zero width no-break space. */
const ZERO_WIDTH_RE = /[\u200B-\u200D\u2060\uFEFF]/gu;
const ZERO_WIDTH_TEST_RE = /[\u200B-\u200D\u2060\uFEFF]/u;

/**
 * Break-it 1.7: invisible characters that change nothing on the page but split a word, a number or a defined term for a search, a
 * comparison or a copy ("1\u200B000" is not "1000"). Only reported (a lawyer may paste them); never rejected in a proposal. The joiner
 * of an emoji sequence belongs to the emoji (reported by the emoji check), so emoji are blanked out first.
 */
function auditZeroWidthCharacters(entries: FlatParagraphEntry[]): LegalAuditFinding[] {
  const findings: LegalAuditFinding[] = [];
  let idx = 1;

  for (const entry of entries) {
    const text = entry.text;
    if (!text) continue;
    if (!ZERO_WIDTH_TEST_RE.test(text)) continue;
    const withoutEmoji = text.replace(EMOJI_RE, (token) => ' '.repeat(token.length));
    const hits: Array<{ start: number; code: string }> = [];
    for (const m of withoutEmoji.matchAll(ZERO_WIDTH_RE)) {
      const code = `U+${m[0].charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}`;
      hits.push({ start: m.index ?? 0, code });
    }
    if (hits.length === 0) continue;

    const codes = Array.from(new Set(hits.map((h) => h.code))).slice(0, 4).join(', ');
    findings.push({
      id: `presend_zero_width_${idx++}`,
      category: 'pre_send',
      severity: 'warning',
      ruleId: 'zero_width',
      title:
        hits.length === 1
          ? `Wykryto niewidoczny znak o zerowej szerokości (${codes})`
          : `Wykryto niewidoczne znaki o zerowej szerokości (${hits.length}: ${codes})`,
      description:
        'Akapit zawiera niewidoczny znak o zerowej szerokości (np. U+200B, U+200C, U+200D, U+2060, U+FEFF), zwykle wklejony z innego programu lub strony internetowej. Nie widać go na kartce, ale rozrywa słowo lub liczbę. Sprawdź ten fragment i usuń ukryte znaki przed wysłaniem.',
      why: 'Kwota, termin albo pojęcie zapisane z takim znakiem w środku nie jest tym samym ciągiem znaków co zapisane bez niego: wyszukiwanie, porównanie wersji i kopiowanie mogą dać inny wynik, niż widać na kartce.',
      anchorId: entry.anchorId,
      locationLabel: entry.locationLabel,
      excerpt: makeExcerpt(text, hits[0].start, 1),
    });
  }

  return findings;
}

function auditPreSend(
  entries: FlatParagraphEntry[],
  mode: WorkMode,
  options: LegalAuditOptions | undefined,
  polish: boolean,
): { findings: LegalAuditFinding[]; reviewSuppressed: number } {
  const typography = auditTypography(entries, mode, options, polish);
  return {
    findings: [
      ...auditPlaceholders(entries, polish),
      ...auditEmojis(entries),
      ...auditBidiControls(entries),
      ...auditZeroWidthCharacters(entries),
      ...(polish ? auditConfusablePairs(entries) : []),
      ...typography.findings,
      ...auditHyperlinksAndUrls(entries),
    ],
    reviewSuppressed: typography.reviewSuppressed,
  };
}

export const DEFAULT_AUDIT_CHECKS: AuditCheckType[] = ['definitions', 'cross_refs', 'citations', 'pre_send'];

export function runLegalAudit(
  model: DocumentModel,
  checks: AuditCheckType[] = DEFAULT_AUDIT_CHECKS,
  options?: LegalAuditOptions
): LegalAuditReport {
  const ownAuthors = new Set<string>(
    options?.ownAuthors && options.ownAuthors.length > 0 ? options.ownAuthors : ['Asystent'],
  );
  const entries = flattenParagraphs(model.blocks, ownAuthors);
  // The rules about defined terms, § references, party roles, citations and Polish punctuation know only Polish. On another
  // language they would report nonsense or a false "all clear", so they are not run, and the report says so.
  const polish = isPolishText(entries.map((entry) => entry.text));
  if (!polish) checks = checks.filter((check) => check === 'pre_send');
  const stableIdByAnchor = new Map<string, string>();
  for (const entry of entries) {
    if (entry.stableId) stableIdByAnchor.set(entry.anchorId, entry.stableId);
  }
  const findings: LegalAuditFinding[] = [];
  let reviewSuppressed = 0;
  let crossRefSummary: CrossRefAuditSummary = {
    totalReferencesFound: 0,
    checkedReferences: 0,
    brokenReferences: 0,
    uncheckedReferences: 0,
    uncheckedAutoNumberedCount: 0,
    summarySentence: 'Audyt nie uruchamiał kontroli odesłań.',
  };

  if (checks.includes('definitions')) {
    findings.push(...auditDefinitions(entries));
  }
  if (checks.includes('cross_refs')) {
    const xref = auditCrossReferences(entries);
    findings.push(...xref.findings);
    crossRefSummary = xref.summary;
  }
  if (checks.includes('citations')) {
    findings.push(...auditCitations(model, entries, ownAuthors));
  }
  if (checks.includes('pre_send')) {
    const pre = auditPreSend(entries, model.mode, options, polish);
    findings.push(...pre.findings);
    reviewSuppressed = pre.reviewSuppressed;
  }

  // Attach stableId + deterministic content fingerprint (preserving document order).
  for (const finding of findings) {
    if (!finding.stableId) {
      const sid = stableIdByAnchor.get(finding.anchorId);
      if (sid) finding.stableId = sid;
    }
    if (!finding.fingerprint) {
      finding.fingerprint = computeAuditFindingFingerprint(finding);
    }
  }

  const definitions = findings.filter((f) => f.category === 'definitions').length;
  const crossRefs = findings.filter((f) => f.category === 'cross_refs').length;
  const citations = findings.filter((f) => f.category === 'citations').length;
  const preSend = findings.filter((f) => f.category === 'pre_send').length;
  const errors = findings.filter((f) => f.severity === 'error').length;
  const warnings = findings.filter((f) => f.severity === 'warning').length;
  const info = findings.filter((f) => f.severity === 'info').length;
  const actionable = errors + warnings;

  return {
    docId: model.docId,
    docRevision: model.docRevision,
    generatedAt: new Date().toISOString(),
    checksRun: checks,
    ...(polish ? {} : { documentLanguage: 'other' as const }),
    mode: model.mode,
    ...(options?.includeOrphanSpaces === true ? { includeOrphanSpaces: true } : {}),
    crossRefSummary,
    summary: {
      total: findings.length,
      definitions,
      crossRefs,
      citations,
      preSend,
      openVerificationFlags: countOpenVerificationFlags(model),
      errors,
      warnings,
      info,
      actionable,
      ...(reviewSuppressed > 0 ? { reviewSuppressed } : {}),
    },
    findings,
  };
}

export function countOpenVerificationFlags(model: DocumentModel): number {
  let count = 0;
  const seenChangeIds = new Set<string>();

  const inspectPara = (para: ParagraphBlock) => {
    for (const seg of para.segments) {
      if (seg.type === 'ins') {
        const isOpen = seg.verifications?.length
          ? hasOpenVerificationFlag(seg.verifications)
          : Boolean(seg.needsVerification);
        if (isOpen) {
          const key = seg.changeId || seg.id;
          if (!seenChangeIds.has(key)) {
            seenChangeIds.add(key);
            count++;
          }
        }
      }
    }
  };

  for (const block of model.blocks) {
    if (block.kind === 'paragraph') {
      inspectPara(block);
    } else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const para of cell.paragraphs) {
            inspectPara(para);
          }
        }
      }
    }
  }

  for (const comment of model.comments) {
    if (!comment.resolved) {
      const commentOpen = comment.verifications?.length
        ? hasOpenVerificationFlag(comment.verifications)
        : Boolean(comment.needsVerification);
      if (commentOpen) count++;
    }
    for (const reply of comment.replies) {
      const replyOpen = reply.verifications?.length
        ? hasOpenVerificationFlag(reply.verifications)
        : Boolean(reply.needsVerification);
      if (replyOpen) count++;
    }
  }

  return count;
}

function applyTypographyToRuns(runs: string[]): string[] {
  type Edit = { start: number; end: number; text: string };
  const replace = (pattern: RegExp, matches: (match: RegExpMatchArray) => Edit[]) => {
    const edits = Array.from(runs.join('').matchAll(pattern)).flatMap(matches);
    if (!edits.length) return;
    let start = 0;
    let index = 0;
    runs = runs.map((run) => {
      const end = start + run.length;
      let cursor = start;
      let output = '';
      while (index < edits.length && edits[index].start < end) {
        const edit = edits[index];
        output += run.slice(cursor - start, Math.max(cursor, edit.start) - start);
        if (edit.start >= start) output += edit.text;
        cursor = Math.min(end, edit.end);
        if (edit.end > end) break;
        index++;
      }
      output += run.slice(cursor - start);
      start = end;
      return output;
    });
  };
  const replaceSpace = (match: RegExpMatchArray): Edit[] => {
    const start = match.index! + match[1].length;
    return [{ start, end: match.index! + match[0].length - match[2].length, text: '\u00A0' }];
  };
  replace(/ - /g, ({ index }) => [{ start: index! + 1, end: index! + 2, text: '–' }]);
  replace(/"([^"\r\n]+)"/g, (match) => {
    const start = match.index!;
    const end = start + match[0].length;
    return [{ start, end: start + 1, text: '„' }, { start: end - 1, end, text: '”' }];
  });
  // R5b-B2: the character before the letter is looked at, not consumed, so single-letter words one after another
  // (`a w szczególności`) all get their no-break space in one pass; the rules give the final text at once (a second
  // pass changes nothing), which folio's rewrite of an insertion relies on.
  replace(/(?<=^|[\s(„])([wziaouWZIAOU]) (?=\S)/g, (match) => {
    const end = match.index! + match[0].length;
    return [{ start: end - 1, end, text: '\u00A0' }];
  });
  replace(/(\d)\s+(zł|PLN|EUR|USD|%|r\.)/g, replaceSpace);
  replace(/(§|nr|ust\.|pkt|art\.)\s+(\d)/gi, replaceSpace);
  return runs;
}

export function applyPolishTypographyToText(text: string): string {
  return applyTypographyToRuns([text])[0];
}

export interface TypographyApplyResult {
  status: 'applied' | 'rejected';
  reason?: string;
  updatedSegments: number;
  docRevision: number;
}

/**
 * One segment the typography rules change: the plain text of the whole document (`full_clean_no_track_changes`) or an
 * insertion of the assistant (both scopes). R5b: both engines read the same list, so the rules are the same.
 */
export interface TypographyUpdate {
  para: ParagraphBlock;
  segment: TextSegment;
  text: string;
  runs: TextSegment['revisionRuns'];
}

/** The segments the typography of `scope` changes, with their new text; changes nothing. */
export function typographyUpdates(model: DocumentModel, scope: TypographyScope): TypographyUpdate[] {
  const updates: TypographyUpdate[] = [];
  const paragraphs = model.blocks.flatMap((block) => block.kind === 'paragraph'
    ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
  for (const para of paragraphs) {
    let plain: TextSegment[] = [];
    const flushPlain = () => {
      if (!plain.length) return;
      const texts = applyTypographyToRuns(plain.map((segment) => segment.text));
      plain.forEach((segment, i) => {
        if (texts[i] !== segment.text) updates.push({ para, segment, text: texts[i], runs: undefined });
      });
      plain = [];
    };
    for (const seg of para.segments) {
      if (seg.type === 'text' && !seg.rawInlineXml && !seg.hidden && scope === 'full_clean_no_track_changes') {
        plain.push(seg);
        continue;
      }
      flushPlain();
      if (seg.type !== 'ins' || seg.hidden || seg.rawRevisionXml || (seg.author && seg.author !== 'Asystent')) continue;
      const sourceRuns = seg.revisionRuns ?? [seg];
      const texts = applyTypographyToRuns(sourceRuns.map((run) => run.text));
      const text = texts.join('');
      if (text === seg.text) continue;
      const runs = seg.revisionRuns?.map((run, i) => ({ ...run, text: texts[i] }));
      updates.push({ para, segment: seg, text, runs });
    }
    flushPlain();
  }
  return updates;
}

/** The safety lock both engines give for whole-document typography in review mode. */
export const TYPOGRAPHY_REVIEW_LOCK =
  'Blokada bezpieczeństwa: typografia dla całego dokumentu jest zablokowana w trybie „Recenzja umowy” (Track Changes), aby nie zalać umowy drugiej strony setkami dymków. Użyj zakresu „new_changes_only” albo przełącz na tryb „Własny projekt”.';

export function applyTypographyToDocument(
  model: DocumentModel,
  scope: TypographyScope
): TypographyApplyResult {
  if (scope === 'full_clean_no_track_changes' && model.mode === 'review') {
    return {
      status: 'rejected',
      reason: TYPOGRAPHY_REVIEW_LOCK,
      updatedSegments: 0,
      docRevision: model.docRevision,
    };
  }

  const updates = typographyUpdates(model, scope);
  const blocker = updates.find(({ para }) => para.paragraphRewriteBlocker)?.para.paragraphRewriteBlocker;
  if (blocker) {
    return { status: 'rejected', reason: blocker, updatedSegments: 0, docRevision: model.docRevision };
  }

  if (updates.length > 0) {
    const dirty = new Set(model.dirtyAnchors ?? []);
    for (const { para, segment, text, runs } of updates) {
      segment.text = text;
      segment.revisionRuns = runs;
      para.dirty = true;
      dirty.add(para.anchorId);
    }
    model.dirtyAnchors = Array.from(dirty);
    model.docRevision += 1;
  }

  return {
    status: 'applied',
    updatedSegments: updates.length,
    docRevision: model.docRevision,
  };
}
