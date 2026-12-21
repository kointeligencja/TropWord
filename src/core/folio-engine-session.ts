import {
  FolioDocxReviewer,
  createFolioAITextRangeHandle,
  type FolioAIEditSnapshot,
  type FolioReviewChange,
  type FolioReviewComment,
} from '@stll/folio-core/server';
import type {
  ApplyResult,
  BatchStepResult,
  CitationVerification,
  CommentThread,
  DocumentModel,
  DocumentSnapshot,
  ParagraphBlock,
  TextSegment,
  TrackedChangeSummary,
  TypographyScope,
  ValidatedBatchStep,
  ValidatedCommentCommand,
  ValidatedEditCommand,
  ValidatedInsertParagraphCommand,
  WorkMode,
} from './types';
import type { TypographyApplyResult, TypographyUpdate } from './legal-audit';
import { TYPOGRAPHY_REVIEW_LOCK, hasOpenVerificationFlag, normalizeCitationVerifications, typographyUpdates } from './legal-audit';
import { textHunks } from './text-hunks';
import { getStructuredSnapshot } from './editor-adapter';
import { foreignChangeKeys, foreignChangeKeysByChange, parseDocxBuffer, resolveStoryChange, type ForeignChangeKey } from './docx-model';
import { applyXmlEdits, documentParagraphPlaces, packageExportParts, passiveWordParts, repairParagraphContainers, storyPartName, storyPartsByDocument, unsupportedStoryChange, type XmlEdit } from './ooxml-structure';
import { paraIdAt, w14ParaIdOf, w14Prefixes, withParaIds } from './para-ids';
import { withCommentParaIds } from './comment-para-ids';
import { NO_UTF16_PARTS, fromFolioView, toFolioView, utf16Parts, type Utf16Parts } from './folio-input';
import { renumberRevisions, revisionTagIds, stableRevisionIds, type RevisionSignature, type Shortened, type ShortenedInDecision } from './folio-revision-ids';
import { batchRewriteMismatch, decisionMismatch, proposalMismatch, revisionOffsets, rewriteMismatch } from './revision-views';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { declaredAsUtf8, decodeXmlBytes, escapeXml, unescapeXml, xmlAttribute } from './xml-text';
import { readZipPackage } from './zip-cache';
import JSZip from 'jszip';
import {
  findAllOccurrences,
  findParagraphByAnchor,
  getNormalizedParagraphText,
  rangeOverlapsHiddenSegment,
} from './anchor-validator';
import { describeScopeViolation } from './scope-guard';
import { rejectBlockSdtInsertedMarkXml } from './block-sdt-mark';
import { collectForeignElements, ForeignInvariantError, foreignBoundaryAtOwnInsertion, readForeignPackageParts, type OperationEdit } from './foreign-invariant';
import type {
  BatchSessionOutcome,
  EngineOpenMeta,
  EngineSession,
  ResolveByAuthorOutcome,
  SessionMetadata,
  SnapshotOptions,
  VerifiedBytes,
} from './engine-session';
import { equalBytes } from './bytes';

const ASSISTANT = 'Asystent';
const unpaired = (anchorId: string) =>
  `nie zastosowano: kotwicy ${anchorId} nie powiązano z akapitem silnika folio (sprawdzono w14:paraId akapitu kotwicy w word/document.xml wśród akapitów folio); dokument się nie zmienił.`;
/** Text compared with what the agent asked for: NBSP and narrow NBSP as a space, no non-breaking or soft hyphen. */
const comparable = (text: string) => text.replace(/[\u00a0\u202f]/g, ' ').replace(/[\u2011\u00ad]/g, '');
/** A sentence when folio's text in [start, end) is not `wanted` (finding 6: refuse rather than edit the wrong place). */
function rangeMismatch(anchorId: string, field: 'oldText' | 'quote', wanted: string, folioText: string, start: number, end: number): string | null {
  const found = folioText.slice(start, end);
  if (comparable(found) === comparable(wanted)) return null;
  return `nie zastosowano: w akapicie silnika folio dla kotwicy ${anchorId} w miejscu wyliczonym z inspect_document stoi „${found}”, a nie ${field} „${wanted}” (porównano znak po znaku; spacja niełamliwa = spacja, bez łącznika niełamliwego i miękkiego); dokument się nie zmienił.`;
}
const NO_RANGE = 'nie zastosowano: silnik folio nie zbudował zakresu tekstu dla tej operacji (createFolioAITextRangeHandle nie zwrócił zakresu); dokument się nie zmienił.';
const REPACK_REFUSED = 'nie zastosowano: silnik folio odmówił zapisu pakietu (także z pełnym przepakowaniem); kopia robocza się nie zmieniła.';
const COMMENT_PARTS = [
  'word/comments.xml',
  'word/commentsExtended.xml',
  'word/commentsIds.xml',
  'word/commentsExtensible.xml',
  'word/people.xml',
  '[Content_Types].xml',
  'word/_rels/document.xml.rels',
];

type ChangeMeta = SessionMetadata['changeReasons'][string];
type CommentMeta = SessionMetadata['commentMeta'][string];

interface FolioBlock {
  id: string;
  kind: string;
  text?: string;
  table?: { tableIndex: number; outerTableIndex?: number; rowIndex: number; cellIndex: number };
}

/** R5b: one listed change ready to be decided (see planDecision). */
interface DecisionPlan {
  changeId: string;
  group: string[];
  ids: number[];
  targets: number[];
  blocks: string[];
}

interface SavedState {
  docRevision: number;
  mode: WorkMode;
  lastCheckpointAt: string | null;
  changeMeta: Map<string, ChangeMeta>;
  commentMeta: Map<string, CommentMeta>;
  resolved: Map<string, boolean>;
}

const toArrayBuffer = (bytes: Uint8Array): ArrayBuffer => {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
};

/**
 * Maps offsets in the projection's visible text (no footnote markers, no tabs) to offsets in folio's block text
 * (which carries `[^1]`, `\t` and similar). The projection text must be a subsequence of folio's text; returns
 * null when it is not, so the caller refuses instead of editing the wrong place.
 */
export function mapOffsets(projected: string, folio: string): number[] | null {
  const map: number[] = [];
  let j = 0;
  for (let i = 0; i < projected.length; i++) {
    const ch = projected[i];
    while (j < folio.length && !sameChar(folio[j], ch)) j++;
    if (j >= folio.length) return null;
    map.push(j);
    j++;
  }
  map.push(j);
  return map;
}

/** A23: a non-breaking space in the document matches an ordinary space (and the other way round). */
function sameChar(a: string, b: string): boolean {
  if (a === b) return true;
  const space = (c: string) => c === ' ' || c === ' ' || c === ' ';
  return space(a) && space(b);
}

/**
 * Maps offsets in the projection's text to offsets in folio's block text (which carries `[^1]`, `\t` and omits
 * `w:vanish`/`w:specVanish`/`w:webHidden` hidden runs). When `paragraph` carries hidden segments, their characters
 * are skipped cleanly so visible runs in the same paragraph remain editable while hidden runs stay protected (QA R2 P1-5).
 */
export function mapParagraphOffsets(paragraph: ParagraphBlock, folio: string): number[] | null {
  const hasHidden = paragraph.segments.some((seg) => seg.type !== 'del' && seg.hidden);
  if (!hasHidden) return mapOffsets(getNormalizedParagraphText(paragraph), folio);
  const map: number[] = [];
  let j = 0;
  for (const seg of paragraph.segments) {
    if (seg.type === 'del') continue;
    if (seg.hidden) {
      for (let k = 0; k < seg.text.length; k++) map.push(j);
      continue;
    }
    for (let k = 0; k < seg.text.length; k++) {
      const ch = seg.text[k];
      while (j < folio.length && !sameChar(folio[j], ch)) j++;
      if (j >= folio.length) return null;
      map.push(j);
      j++;
    }
  }
  map.push(j);
  return map;
}

/** Visible non-hidden text of a paragraph for pairing with folio blocks (folio omits w:vanish runs). */
function getVisibleNonHiddenParagraphText(paragraph: ParagraphBlock): string {
  return paragraph.segments
    .filter((seg) => seg.type !== 'del' && !seg.hidden)
    .map((seg) => seg.text)
    .join('');
}

function paragraphsOf(model: DocumentModel): ParagraphBlock[] {
  const list: ParagraphBlock[] = [];
  for (const block of model.blocks) {
    if (block.kind === 'paragraph') list.push(block);
    else for (const row of block.rows) for (const cell of row.cells) for (const p of cell.paragraphs) list.push(p);
  }
  return list;
}

interface ProjectedAnchor {
  anchorId: string;
  text: string;
  table?: { tableIndex: number; rowIndex: number; colIndex: number };
}

function projectedAnchors(model: DocumentModel): ProjectedAnchor[] {
  const list: ProjectedAnchor[] = [];
  for (const block of model.blocks) {
    if (block.kind === 'paragraph') {
      list.push({ anchorId: block.anchorId, text: getVisibleNonHiddenParagraphText(block) });
    } else {
      const tableIndex = Number(/^tbl_(\d+)/.exec(block.tableId)?.[1] ?? -1);
      for (const row of block.rows) for (const cell of row.cells) for (const p of cell.paragraphs) {
        list.push({ anchorId: p.anchorId, text: getVisibleNonHiddenParagraphText(p), table: { tableIndex, rowIndex: row.rowIndex, colIndex: cell.colIndex } });
      }
    }
  }
  return list;
}

/**
 * Anchors `p_NNN` / `tbl_…` come from block order (the read projection); this pairs each with the folio block
 * (its `paraId` after the first save) in the same order. A table-cell anchor pairs only with a block of the same
 * top-level table, row and cell; the anchor's text must be a subsequence of the block's text.
 */
export function pairAnchors(anchors: readonly ProjectedAnchor[], blocks: readonly FolioBlock[]): Map<string, string> {
  const pairs = new Map<string, string>();
  let j = 0;
  for (const anchor of anchors) {
    for (let k = j; k < blocks.length; k++) {
      const block = blocks[k];
      if (block.kind === 'diagnostic' || typeof block.text !== 'string') continue;
      const inTable = Boolean(block.table);
      if (inTable !== Boolean(anchor.table)) continue;
      if (anchor.table && block.table) {
        const outer = block.table.outerTableIndex ?? block.table.tableIndex;
        if (outer !== anchor.table.tableIndex || block.table.tableIndex !== outer) continue;
        if (block.table.rowIndex !== anchor.table.rowIndex || block.table.cellIndex !== anchor.table.colIndex) continue;
      }
      if (!mapOffsets(anchor.text, block.text)) continue;
      // An empty anchor pairs only with a block that also reads as empty: folio's text may still hold a tab or a
      // note marker, which the read projection does not show (a tab-only paragraph is empty in inspect_document).
      if (anchor.text === '' && !anchor.table && block.text.replace(/\[\^[^\]]*\]/g, '').replace(/\t/g, '') !== '') continue;
      pairs.set(anchor.anchorId, block.id);
      j = k + 1;
      break;
    }
  }
  return pairs;
}

/**
 * R2d: anchor → folio block by the paragraph's w14:paraId in the same bytes (folio uses the paraId as the block id).
 * A paraId that two paragraphs share, or that folio does not list, leaves the anchor unpaired (a refusal later).
 */
export function pairByParaId(documentXml: string, blocks: readonly FolioBlock[]): Map<string, string> {
  const byId = new Map(blocks.filter((b) => b.kind !== 'diagnostic').map((b) => [b.id.toUpperCase(), b.id]));
  const prefixes = w14Prefixes(documentXml);
  const places = documentParagraphPlaces(documentXml).map((place) => ({ anchorId: place.anchorId, id: paraIdAt(documentXml, place.start, prefixes) }));
  const count = new Map<string, number>();
  for (const { id } of places) if (id) count.set(id, (count.get(id) ?? 0) + 1);
  const pairs = new Map<string, string>();
  for (const { anchorId, id } of places) {
    if (id && count.get(id) === 1 && byId.has(id)) pairs.set(anchorId, byId.get(id)!);
  }
  return pairs;
}

const refusal = (reason: string): ApplyResult => ({ status: 'rejected', reason });

const RESOLVE_TOGETHER = new Set([
  'insertion',
  'deletion',
  'paragraphMarkInserted',
  'paragraphMarkDeleted',
  'formatting',
  'paragraphPropertiesChanged',
]);

const INLINE_CONTENT_TAGS = new Set([
  'w:tab', 'w:br', 'w:cr', 'w:noBreakHyphen', 'w:softHyphen',
  'w:sym', 'w:drawing', 'w:pict', 'w:object', 'w:footnoteReference', 'w:endnoteReference',
]);

/**
 * Optimization hint for bulk decisions: finds revision w:ids in `candidateIds` whose resolution under `action`
 * would empty the entire range of at least one comment in `word/document.xml` (accepting deletions or rejecting
 * insertions that cover all content between `<w:commentRangeStart>` and `<w:commentRangeEnd>`). Folio drops such
 * comments, causing the scope guard to refuse the whole batch. Isolating those few plans up front lets the rest of
 * the batch commit in one step; every deferred plan is still decided and guarded individually in the fallback loop.
 */
export function commentWholeRangeRiskIds(
  xml: string,
  candidateIds: ReadonlySet<number>,
  action: 'accept' | 'reject',
): Set<number> {
  if (candidateIds.size === 0 || !xml.includes('commentRangeStart')) return new Set();
  const insStack: number[] = [];
  const delStack: number[] = [];
  const marks: Array<{ ins?: number; del?: number }> = [];
  const activeComments = new Set<string>();
  const commentState = new Map<string, { surviving: boolean; removingIds: Set<number> }>();
  let inText = false;
  let pPr = 0;
  let skip = 0;

  const recordContent = (removing: readonly number[]) => {
    if (activeComments.size === 0) return;
    for (const cid of activeComments) {
      const state = commentState.get(cid);
      if (!state) continue;
      if (removing.length === 0) {
        state.surviving = true;
      } else {
        for (const id of removing) state.removingIds.add(id);
      }
    }
  };

  const activeRemovers = (): number[] => {
    const stack = action === 'accept' ? delStack : insStack;
    if (stack.length === 0) return [];
    return stack.filter((id) => candidateIds.has(id));
  };

  for (const token of xml.match(/<[^>]*>|[^<]+/g) ?? []) {
    if (token[0] !== '<') {
      if (inText && skip === 0 && activeComments.size > 0 && token.length > 0) {
        recordContent(activeRemovers());
      }
      continue;
    }
    const name = /^<\/?([\w.-]+:[\w.-]+|[\w.-]+)/.exec(token)?.[1] ?? '';
    const closing = token.startsWith('</');
    const selfClosing = token.endsWith('/>');
    if (name === 'mc:Fallback') {
      if (closing) skip = Math.max(0, skip - 1);
      else if (!selfClosing) skip += 1;
      continue;
    }
    if (skip > 0) continue;
    switch (name) {
      case 'w:commentRangeStart':
        if (!closing) {
          const cid = xmlAttribute(token, 'w:id');
          if (cid !== undefined) {
            activeComments.add(cid);
            if (!commentState.has(cid)) commentState.set(cid, { surviving: false, removingIds: new Set() });
          }
        }
        break;
      case 'w:commentRangeEnd':
        if (!closing) {
          const cid = xmlAttribute(token, 'w:id');
          if (cid !== undefined) activeComments.delete(cid);
        }
        break;
      case 'w:p':
        if (closing) {
          const mark = marks.pop() ?? {};
          if (activeComments.size > 0) {
            const markId = action === 'accept' ? mark.del : mark.ins;
            recordContent(markId !== undefined && candidateIds.has(markId) ? [markId] : []);
          }
        } else if (selfClosing) {
          if (activeComments.size > 0) recordContent([]);
        } else {
          marks.push({});
        }
        break;
      case 'w:pPr':
        if (closing) pPr = Math.max(0, pPr - 1);
        else if (!selfClosing) pPr += 1;
        break;
      case 'w:ins':
      case 'w:moveTo':
      case 'w:del':
      case 'w:moveFrom': {
        const kind = name === 'w:ins' || name === 'w:moveTo' ? 'ins' : 'del';
        const stack = kind === 'ins' ? insStack : delStack;
        if (closing) {
          stack.pop();
        } else {
          const id = Number(xmlAttribute(token, 'w:id') ?? -1);
          if (selfClosing) {
            if (pPr > 0 && marks.length > 0 && Number.isFinite(id) && id >= 0) {
              marks[marks.length - 1]![kind] = id;
            }
          } else {
            stack.push(id);
          }
        }
        break;
      }
      case 'w:t':
      case 'w:delText':
        inText = !closing && !selfClosing;
        break;
      default:
        if (!closing && pPr === 0 && activeComments.size > 0 && INLINE_CONTENT_TAGS.has(name)) {
          recordContent(activeRemovers());
        }
        break;
    }
  }

  const risk = new Set<number>();
  for (const state of commentState.values()) {
    if (!state.surviving && state.removingIds.size > 0) {
      for (const id of state.removingIds) risk.add(id);
    }
  }
  return risk;
}

/**
 * Optimization hint for bulk `reject`: finds `<w:ins w:id="..."/>` paragraph-mark revisions on paragraphs nested
 * inside block `<w:sdt>` controls (such as Google Docs redline exports). Folio's own `rejectChange` only strips the
 * mark without merging across the `<w:sdt>` boundary; isolating them up front avoids a doomed batch attempt and
 * bisection so they go straight to `decide()`'s direct-XML merge path (`tryRejectBlockSdtParagraphMark`) under all
 * guards.
 */
export function blockSdtInsertedMarkIds(xml: string, candidateIds: ReadonlySet<number>): Set<number> {
  if (candidateIds.size === 0 || !xml.includes('<w:sdt')) return new Set();
  const risk = new Set<number>();
  let sdtDepth = 0;
  let pPr = 0;
  let skip = 0;
  const inSdtParagraph: boolean[] = [];
  for (const token of xml.match(/<[^>]*>|[^<]+/g) ?? []) {
    if (token[0] !== '<') continue;
    const name = /^<\/?([\w.-]+:[\w.-]+|[\w.-]+)/.exec(token)?.[1] ?? '';
    const closing = token.startsWith('</');
    const selfClosing = token.endsWith('/>');
    if (name === 'mc:Fallback') {
      if (closing) skip = Math.max(0, skip - 1);
      else if (!selfClosing) skip += 1;
      continue;
    }
    if (skip > 0) continue;
    if (name === 'w:sdt') {
      if (closing) sdtDepth = Math.max(0, sdtDepth - 1);
      else if (!selfClosing) sdtDepth += 1;
    } else if (name === 'w:p') {
      if (closing) inSdtParagraph.pop();
      else if (!selfClosing) inSdtParagraph.push(sdtDepth > 0);
    } else if (name === 'w:pPr') {
      if (closing) pPr = Math.max(0, pPr - 1);
      else if (!selfClosing) pPr += 1;
    } else if (name === 'w:ins' && selfClosing && pPr > 0 && inSdtParagraph.at(-1)) {
      const m = /\sw:id\s*=\s*(?:"(\d+)"|'(\d+)')/.exec(token);
      const id = m ? Number(m[1] ?? m[2]) : -1;
      if (candidateIds.has(id)) risk.add(id);
    }
  }
  return risk;
}

/**
 * Explanation attached to non-body changes outside resolvable story parts (headers, footers, footnotes, endnotes).
 */
export const FOLIO_STORY_RESOLUTION_MESSAGE =
  'Tej zmiany poza treścią główną nie można rozstrzygnąć pojedynczo w TropWord — rozstrzygnij ją w zewnętrznym edytorze (np. Word lub WordCraft).';

const STORY_PART_CHANGE_ID = /^part:(word\/(?:header[^/]*|footer[^/]*|footnotes|endnotes)\.xml):/i;

/**
 * Decide the ordinary body changes in one commit. Keep the saved XML checks
 * independent of the reviewer's in-memory receipt.
 */
function resolveTogether(reviewer: FolioDocxReviewer, ids: readonly number[], action: 'accept' | 'reject'): ReadonlyMap<number, number | null> | undefined | string {
  const kinds = new Map(reviewer.getChanges().map((change) => [change.id, change.type]));
  const batchIds = ids.filter((id) => RESOLVE_TOGETHER.has(kinds.get(id) ?? ''));
  if (batchIds.length < 2) return undefined;
  try {
    const decision = reviewer.resolveChanges(batchIds, action, 'keep-point');
    if (decision.status === 'refused') {
      if (decision.reason === 'ambiguous') return 'nie zastosowano: nie można jednoznacznie przypisać zmian po tej decyzji.';
      return undefined;
    }
    return new Map(decision.changes.map(({ before, after }) => [before.id, after?.id ?? null]));
  } catch {
    return 'nie zastosowano: silnik folio przerwał rozstrzyganie zmian naraz; przywrócono stan sprzed decyzji i decyzji nie zapisano.';
  }
}

/**
 * What one folio step may change: its parts and paragraphs (scope guard); R2g: which view the step must keep (R for
 * a tracked proposal and a rejection, A for an acceptance), and a post-condition on word/document.xml before and after.
 */
interface CommitScope {
  parts: readonly string[];
  paragraphs: (blocks: readonly FolioBlock[], before: Set<string>) => Set<string>;
  preserves?: 'R' | 'A';
  post?: (beforeXml: string, afterXml: string) => string | null;
  /** QA R4: a last change to word/document.xml before the checks (still checked by every guard). */
  transform?: (beforeXml: string, afterXml: string) => string;
  /**
   * R5b-F (F2), R5b-G: a decision and the w:ids it decides: an insertion that only lost text (a deletion nested in it
   * decided) keeps its w:id when that is unambiguous.
   */
  decided?: ReadonlySet<number>;
  /** D15: the decision action ('accept' | 'reject'), used to preserve comments whose whole range text was removed. */
  decisionAction?: 'accept' | 'reject';
  /** D18: notified when stableRevisionBytes renumbers new revision w:ids, so batch attribution maps old -> final w:id. */
  onRenumber?: (map: Map<number, number>) => void;
}

/**
 * Decoded word/document.xml per Uint8Array instance. Package bytes are never mutated in place (every change produces a
 * new array), so the same instance always decodes to the same XML; repeated calls skip the unzip.
 */
const documentXmlCache = new WeakMap<Uint8Array, Promise<string>>();

/**
 * QA R4 (real contracts): folio gives an inserted paragraph the neighbour's paragraph properties but writes its text in a
 * run without run properties, so a clause between Arial or Cambria paragraphs came out in the style's font (Courier New,
 * Calibri). The new paragraph's runs without properties get the run properties of the neighbour's first text run
 * (revision marks left out). Only the paragraph that is new after the operation and holds the inserted text is touched.
 */
export function inheritRunFormatting(beforeXml: string, afterXml: string, neighbourParaId: string, text: string, defaultStyleId = 'Normal', claimed?: Set<string>): string {
  const paragraphs = [...afterXml.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)];
  const idOf = (p: string) => /\sw14:paraId="([0-9A-Fa-f]+)"/.exec(/^<w:p\b[^>]*>/.exec(p)?.[0] ?? '')?.[1]?.toUpperCase();
  const neighbour = paragraphs.find((m) => idOf(m[0]) === neighbourParaId.toUpperCase())?.[0];
  if (!neighbour) return afterXml;
  // No pStyle means the default paragraph style.
  const styleOf = (p: string) => /^<w:p\b[^>]*>\s*<w:pPr\b[^>]*>[\s\S]*?<w:pStyle w:val="([^"]+)"/.exec(p.replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/g, ''))?.[1] ?? defaultStyleId;
  const runPropsOf = (p: string) => {
    const body = p.replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/, '');
    const run = [...body.matchAll(/<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g)].find((m) => /<w:t\b/.test(m[1]));
    return run ? /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(run[1])?.[0] : undefined;
  };
  const beforeIds = new Set([...beforeXml.matchAll(/<w:p\b[^>]*\sw14:paraId="([0-9A-Fa-f]+)"/g)].map((m) => m[1].toUpperCase()));
  const target = paragraphs.find((m) => {
    const id = idOf(m[0]);
    if (!id || beforeIds.has(id) || claimed?.has(id)) return false;
    const plain = [...m[0].matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('');
    return plain.includes(text.slice(0, 40).replace(/&/g, '&amp;').replace(/</g, '&lt;'));
  });
  if (!target) return afterXml;
  const targetId = idOf(target[0]);
  if (targetId) claimed?.add(targetId);
  // The run properties come from a paragraph of the new paragraph's own style: the neighbour when they share it, else the
  // nearest other paragraph of that style (QA R4 round 3: after a heading the clause must not copy the heading's bold).
  const style = styleOf(target[0]);
  const source = styleOf(neighbour) === style ? neighbour
    : paragraphs.slice(paragraphs.indexOf(target) + 1).concat(paragraphs.slice(0, paragraphs.indexOf(target)).reverse())
      .map((m) => m[0]).find((p) => beforeIds.has(idOf(p) ?? '') && styleOf(p) === style && runPropsOf(p) !== undefined);
  const rPr = source ? runPropsOf(source) : undefined;
  if (!rPr) return afterXml;
  const clean = rPr.replace(/<w:rPrChange\b[\s\S]*?<\/w:rPrChange>/g, '').replace(/<w:(?:ins|del|moveFrom|moveTo)\b[^>]*\/>/g, '');
  if (clean === '<w:rPr></w:rPr>') return afterXml;
  const fixed = target[0].replace(/(<w:pPr\b[\s\S]*?<\/w:pPr>)?([\s\S]*)/, (_all, pPr: string | undefined, rest: string) =>
    (pPr ?? '') + rest.replace(/<w:r>(?!\s*<w:rPr>)/g, `<w:r>${clean}`).replace(/<w:r( [^>]*)>(?!\s*<w:rPr>)/g, `<w:r$1>${clean}`));
  return afterXml.slice(0, target.index!) + fixed + afterXml.slice(target.index! + target[0].length);
}

export function documentXml(bytes: Uint8Array): Promise<string> {
  let cached = documentXmlCache.get(bytes);
  if (!cached) {
    cached = (async () => (await (await readZipPackage(bytes)).xmlText('word/document.xml')) ?? '')();
    documentXmlCache.set(bytes, cached);
    cached.catch(() => documentXmlCache.delete(bytes));
  }
  return cached;
}

const KIND_PL: Record<string, string> = { ins: 'wstawienie', del: 'usunięcie' };

/**
 * The folio engine (`@stll/folio-core` FolioDocxReviewer) behind the EngineSession seam (R2). folio applies the operations and writes the bytes; the read projection (the DocumentModel
 * the validators, the audit and the MCP answers read) is parsed from those bytes after every operation, so
 * anchors stay `p_NNN` / `tbl_…` and change ids are `chg_<w:id>`. Every operation is saved in memory at once and
 * checked by the scope guard; a violation is a refusal and the session returns to its last good bytes.
 */
export class FolioEngineSession implements EngineSession {
  private reviewer: FolioDocxReviewer;
  private current: Uint8Array;
  private good: Uint8Array;
  /** R2f (item 1): every revision w:id this session has seen; a new revision never gets one of them. */
  private readonly revisionIdsSeen = new Set<number>();
  private pending = false;
  private anchorBlocks = new Map<string, string>();
  private documentXml = '';
  /**
   * The bytes the session was opened from and the same bytes with paraIds. Until the first operation a save writes
   * the original bytes (T-02a: open and save change nothing); in memory the session always stands on the ids.
   */
  private opened?: { original: Uint8Array; withIds: Uint8Array };
  /** R7a-2: the parts stored in UTF-16 that folio cannot read; folio sees them as UTF-8 (src/core/folio-input.ts). */
  private utf16: Utf16Parts = NO_UTF16_PARTS;
  private sameBytes = equalBytes;
  private changeMeta = new Map<string, ChangeMeta>();
  private commentMeta = new Map<string, CommentMeta>();
  private resolved = new Map<string, boolean>();
  private saved: SavedState;
  /** True when the last in-memory save had to rewrite the whole package. */
  lastSaveRepacked = false;
  /**
   * R5b: what the main reviewer reads (blocks, changes, comments), read once per state. Each read is a full pass over
   * folio's document; the cache belongs to one reviewer object and is dropped after every call that can change it
   * (an operation, a save, resolving a comment); a new reviewer (restore, reopen) starts without one.
   */
  private readCache?: { reviewer: FolioDocxReviewer; snapshot?: FolioAIEditSnapshot; changes?: FolioReviewChange[]; comments?: FolioReviewComment[] };

  private cached() {
    if (this.readCache?.reviewer !== this.reviewer) this.readCache = { reviewer: this.reviewer };
    return this.readCache;
  }

  private folioSnapshot(): FolioAIEditSnapshot {
    const cache = this.cached();
    return cache.snapshot ??= this.reviewer.snapshot();
  }

  private folioBlocks(): FolioBlock[] {
    return this.folioSnapshot().blocks as unknown as FolioBlock[];
  }

  /**
   * R5b: options for one folio operation on `reviewer`. On the main reviewer folio is given the snapshot this session
   * already read of the same state (the ranges were built from it), instead of reading the whole document again.
   */
  private applyOptions(reviewer: FolioDocxReviewer) {
    return {
      undefinedReferences: 'refuse' as const,
      ...(reviewer === this.reviewer && this.readCache?.reviewer === reviewer && this.readCache.snapshot ? { snapshot: this.readCache.snapshot } : {}),
    };
  }

  private folioChanges(): FolioReviewChange[] {
    const cache = this.cached();
    return cache.changes ??= this.reviewer.getChanges();
  }

  private folioComments(): FolioReviewComment[] {
    const cache = this.cached();
    return cache.comments ??= this.reviewer.getComments();
  }

  private blocksOf(reviewer: FolioDocxReviewer): FolioBlock[] {
    return reviewer === this.reviewer ? this.folioBlocks() : reviewer.snapshot().blocks as unknown as FolioBlock[];
  }

  private changesOf(reviewer: FolioDocxReviewer): FolioReviewChange[] {
    return reviewer === this.reviewer ? this.folioChanges() : reviewer.getChanges();
  }

  private constructor(
    readonly projection: DocumentModel,
    reviewer: FolioDocxReviewer,
    bytes: Uint8Array,
    private readonly meta: EngineOpenMeta,
  ) {
    this.reviewer = reviewer;
    this.current = bytes;
    this.good = bytes;
    this.saved = this.captureState();
  }

  static async open(original: Uint8Array, meta: EngineOpenMeta): Promise<FolioEngineSession> {
    // R2d: every paragraph gets a unique w14:paraId before anything else; anchors pair with folio blocks by it.
    // R4j: and every comment paragraph gets a paraId unique in the package: the identity of a comment is that id and nothing else.
    const bytes = await withCommentParaIds(await withParaIds(original));
    const utf16 = await utf16Parts(bytes);
    const reviewer = await FolioDocxReviewer.fromBuffer(toArrayBuffer(await toFolioView(bytes)), { author: ASSISTANT });
    const model = await parseDocxBuffer(bytes, meta);
    const session = new FolioEngineSession(model, reviewer, bytes, meta);
    session.utf16 = utf16;
    session.opened = { original, withIds: bytes };
    await session.rebuild(bytes, model);
    session.saved = session.captureState();
    return session;
  }

  get lastGoodBytes(): Uint8Array {
    return this.good;
  }

  private captureState(): SavedState {
    return {
      docRevision: this.projection.docRevision,
      mode: this.projection.mode,
      lastCheckpointAt: this.projection.lastCheckpointAt,
      changeMeta: new Map(this.changeMeta),
      commentMeta: new Map(this.commentMeta),
      resolved: new Map(this.resolved),
    };
  }

  /** Re-reads the projection from bytes, keeping the same object (the hub holds a reference to it). */
  private async rebuild(bytes: Uint8Array, parsed?: DocumentModel, preloadedDocumentXml?: string): Promise<void> {
    const model = this.projection;
    const fresh = parsed ?? await parseDocxBuffer(bytes, {
      ...this.meta,
      docRevision: model.docRevision,
      mode: model.mode,
      lastCheckpointAt: model.lastCheckpointAt,
    });
    if (fresh !== model) {
      model.blocks = fresh.blocks;
      model.comments = fresh.comments;
      model.metadata = fresh.metadata;
      for (const map of [storyPartsByDocument, passiveWordParts, packageExportParts] as Array<WeakMap<DocumentModel, never>>) {
        const value = map.get(fresh);
        if (value === undefined) map.delete(model);
        else map.set(model, value);
      }
    }
    model.dirtyAnchors = [];
    model.commentsDirty = false;
    this.foldReplies();
    this.applyMetadata();
    const blocks = this.folioBlocks();
    this.documentXml = preloadedDocumentXml ?? await documentXml(bytes);
    this.anchorBlocks = pairByParaId(this.documentXml, blocks);
  }

  /** KOM-03: a reply in a Word/LibreOffice thread is shown under its parent, not as a thread of its own. */
  private foldReplies(): void {
    const model = this.projection;
    const byOoxml = new Map(model.comments.map((thread) => [thread.ooxmlId ?? thread.id.replace(/^c_/, ''), thread]));
    const drop = new Set<CommentThread>();
    for (const comment of this.folioComments()) {
      const parent = byOoxml.get(String(comment.id));
      if (!parent) continue;
      parent.resolved = comment.done || undefined;
      for (const reply of comment.replies) {
        const thread = byOoxml.get(String(reply.id));
        if (thread && thread !== parent) {
          drop.add(thread);
          parent.replies.push({
            id: thread.id,
            ooxmlId: thread.ooxmlId,
            author: thread.author,
            initials: thread.initials,
            date: thread.date,
            body: thread.body,
          });
        } else if (!thread) {
          parent.replies.push({
            id: `c_${reply.id}`,
            ooxmlId: String(reply.id),
            author: reply.author,
            initials: reply.author.slice(0, 1),
            date: reply.date ?? '',
            body: reply.text,
          });
        }
      }
    }
    if (drop.size) model.comments = model.comments.filter((thread) => !drop.has(thread));
  }

  private applyMetadata(): void {
    const model = this.projection;
    const apply = (target: { reason?: string; legalBasis?: string[]; needsVerification?: boolean; detectedCitations?: string[]; verifications?: CitationVerification[] }, meta: ChangeMeta) => {
      target.reason = meta.reason;
      target.legalBasis = meta.legalBasis;
      target.needsVerification = meta.needsVerification;
      target.detectedCitations = meta.detectedCitations;
      if (meta.verifications) {
        target.verifications = normalizeCitationVerifications(meta.verifications);
        if (target.verifications.length > 0) {
          target.needsVerification = hasOpenVerificationFlag(target.verifications);
        }
      }
    };
    for (const para of paragraphsOf(model)) {
      for (const seg of para.segments) {
        if (seg.type === 'text' || !seg.changeId) continue;
        const meta = this.changeMeta.get(seg.changeId);
        if (meta) apply(seg, meta);
      }
      const paraMeta = para.trackedChangeId ? this.changeMeta.get(para.trackedChangeId) : undefined;
      if (paraMeta) apply(para, paraMeta);
    }
    for (const thread of model.comments) {
      const meta = this.commentMeta.get(thread.id);
      if (meta) {
        thread.category = meta.category;
        if (meta.quote) thread.quote = meta.quote;
        apply(thread, { reason: '', ...meta });
      }
      const resolved = this.resolved.get(thread.id);
      if (resolved !== undefined) thread.resolved = resolved || undefined;
      for (const reply of thread.replies) {
        const replyMeta = meta?.replies?.[reply.id] ?? this.commentMeta.get(reply.id);
        if (replyMeta) apply(reply, { reason: '', ...replyMeta });
      }
    }
  }

  async snapshot(lawyerAuthor: string, options?: SnapshotOptions): Promise<DocumentSnapshot> {
    const snap = await getStructuredSnapshot(this.projection, lawyerAuthor, options);
    // Propagate needsVerification to companion paragraph-mark revisions (e.g. part:word/document.xml:w:ins:16)
    // owned by a flagged insert_paragraph proposal so bulk accept never resolves a flagged paragraph's mark alone,
    // and attach exact companionChangeIds onto each insert_paragraph summary so the UI never displays an extra empty card.
    const flaggedCompanionIds = new Set<string>();
    const partMarkIdsByNumeric = new Map<string, string[]>();
    for (const ch of snap.trackedChanges) {
      const m = /^part:word\/document\.xml:w:(?:ins|del):(\d+)$/.exec(ch.changeId);
      if (m) {
        const list = partMarkIdsByNumeric.get(m[1]) ?? [];
        list.push(ch.changeId);
        partMarkIdsByNumeric.set(m[1], list);
      }
    }
    for (const meta of this.changeMeta.values()) {
      if (!meta.needsVerification || !meta.proposalChangeIds) continue;
      for (const id of meta.proposalChangeIds) {
        const m = /^chg_(\d+)$/.exec(id);
        if (m) flaggedCompanionIds.add(m[1]);
      }
    }
    const folioKnownIds = new Set(this.folioChanges().map((change) => change.id));
    return {
      ...snap,
      trackedChanges: snap.trackedChanges.map((change) => {
        const isNonBodyPart = Boolean(change.partName && change.partName !== 'word/document.xml');
        const isResolvableStoryPart = Boolean(change.partName && storyPartName.test(change.partName));
        const isSpecialChange =
          change.changeId.startsWith('part:') ||
          change.changeId.startsWith('nested:') ||
          change.changeId.startsWith('pkg:');
        const bodyPartMatch = /^part:word\/document\.xml:w:(?:ins|del|moveFrom|moveTo):(\d+)$/.exec(change.changeId);
        // Inline revisions inside w:sdt / w:hyperlink / w:fldSimple in word/document.xml are listed as `part:word/document.xml:…`
        // with `unsupportedStoryChange` by the OOXML projection, but folio can decide them when they are in `folioChanges()`.
        const folioDecidableBodyPart = Boolean(
          bodyPartMatch &&
          change.resolutionMessage === unsupportedStoryChange &&
          folioKnownIds.has(Number(bodyPartMatch[1])),
        );
        const revIds = !isNonBodyPart && !isSpecialChange
          ? this.revisionIds(change.changeId)
          : folioDecidableBodyPart ? [Number(bodyPartMatch![1])] : [];
        const markMatch = /^part:word\/document\.xml:w:(?:ins|del):(\d+)$/.exec(change.changeId);
        const flaggedCompanion = Boolean(markMatch && flaggedCompanionIds.has(markMatch[1]));
        let companionChangeIds: string[] | undefined;
        // QA R4 review: also a whole-paragraph deletion owns the deleted paragraph mark (`part:…:w:del:<id>`).
        if ((change.kind === 'insert_paragraph' || change.kind === 'delete' || change.kind === 'edit') && !isSpecialChange) {
          const proposalIds = this.changeMeta.get(change.changeId)?.proposalChangeIds;
          if (proposalIds && proposalIds.length > 1) {
            const companions: string[] = [];
            for (const pid of proposalIds) {
              if (pid === change.changeId) continue;
              const pm = /^chg_(\d+)$/.exec(pid);
              const matched = pm ? partMarkIdsByNumeric.get(pm[1]) : undefined;
              if (matched) companions.push(...matched);
            }
            if (companions.length > 0) companionChangeIds = companions;
          }
        }
        const withMeta = {
          ...(revIds.length > 0 ? { ...change, revisionIds: revIds } : change),
          ...(folioDecidableBodyPart ? { resolutionMessage: undefined } : {}),
          ...(companionChangeIds ? { companionChangeIds } : {}),
          ...(flaggedCompanion && !change.needsVerification ? { needsVerification: true } : {}),
        };
        if (withMeta.resolutionMessage) return withMeta;
        if (!isNonBodyPart || isResolvableStoryPart) return withMeta;
        return {
          ...withMeta,
          resolutionMessage: FOLIO_STORY_RESOLUTION_MESSAGE,
          unsupportedActions: ['accept', 'reject'],
          canAcceptOnCleanExport:
            withMeta.canAcceptOnCleanExport ?? (withMeta.author === 'Asystent' || withMeta.author === lawyerAuthor),
        };
      }),
    };
  }

  foreignChangeKeys(changeIds: readonly string[]): ForeignChangeKey[] {
    const keys = foreignChangeKeys(this.projection, changeIds);
    // R2h (finding 2): a change nested in another one (`nested:<anchor>:w:del:<w:id>:<hash>`) is not a segment of the
    // projection; its key comes from the id and folio's author of that w:id.
    const authors = new Map(this.folioChanges().map((change) => [change.id, change.author]));
    for (const changeId of changeIds) {
      const match = /^nested:[^:]+:(w:(?:ins|del|moveFrom|moveTo)):(\d+):/.exec(changeId);
      const author = match && authors.get(Number(match[2]));
      if (match && author) keys.push({ part: 'word/document.xml', name: match[1], revisionId: match[2], author });
    }
    return keys;
  }

  foreignChangeKeysByChange(changeIds: readonly string[]): Map<string, ForeignChangeKey[]> {
    const byChange = foreignChangeKeysByChange(this.projection, changeIds);
    if (changeIds.some((id) => id.startsWith('nested:'))) {
      const authors = new Map(this.folioChanges().map((change) => [change.id, change.author]));
      for (const changeId of changeIds) {
        const match = /^nested:[^:]+:(w:(?:ins|del|moveFrom|moveTo)):(\d+):/.exec(changeId);
        const author = match && authors.get(Number(match[2]));
        if (match && author) {
          byChange.get(changeId)!.push({ part: 'word/document.xml', name: match[1], revisionId: match[2], author });
        }
      }
    }
    return byChange;
  }

  private block(anchorId: string): { id: string; text: string } | undefined {
    const id = this.anchorBlocks.get(anchorId);
    if (!id) return undefined;
    const block = this.folioBlocks().find((candidate) => candidate.id === id);
    return block && typeof block.text === 'string' ? { id: block.id, text: block.text } : undefined;
  }

  private anchorText(anchorId: string): string | undefined {
    return projectedAnchors(this.projection).find((anchor) => anchor.anchorId === anchorId)?.text;
  }

  /** folio's text range for an operation; a seam so a test can make it return nothing. */
  rangeHandle(input: Parameters<typeof createFolioAITextRangeHandle>[0]): ReturnType<typeof createFolioAITextRangeHandle> {
    return createFolioAITextRangeHandle(input);
  }

  private changeIds(): Set<string> {
    const ids = new Set<string>();
    for (const para of paragraphsOf(this.projection)) {
      for (const seg of para.segments) if (seg.type !== 'text' && seg.changeId) ids.add(seg.changeId);
      if (para.trackedChangeId) ids.add(para.trackedChangeId);
    }
    return ids;
  }

  /** A folio reviewer over the package as folio can read it (R7a-2: UTF-16 parts as UTF-8). */
  private async openReviewer(bytes: Uint8Array, author: string): Promise<FolioDocxReviewer> {
    return FolioDocxReviewer.fromBuffer(toArrayBuffer(await toFolioView(bytes)), {
      author,
      reservedRevisionIds: [...this.revisionIdsSeen],
    });
  }

  /**
   * Runs folio operations as `author` (the main reviewer for the assistant, a reviewer opened on the current bytes
   * for anyone else), saves in memory, checks the scope and re-reads the projection. Returns a refusal sentence or null.
   */
  private async commit(
    author: string,
    run: (reviewer: FolioDocxReviewer) => string | null,
    scope: CommitScope,
    baseBytes?: Uint8Array,
    isolateReviewer = false,
  ): Promise<string | null> {
    const canFork = isolateReviewer && !baseBytes && author === ASSISTANT;
    const reviewer = baseBytes
      ? await this.openReviewer(baseBytes, author)
      : canFork
        ? this.reviewer.fork()
        : author === ASSISTANT
          ? this.reviewer
          : await this.openReviewer(this.current, author);
    const beforeBlocks = new Set(this.blocksOf(reviewer).map((block) => block.id));
    try {
      return await this.commitSteps(reviewer, run, scope, beforeBlocks, canFork);
    } catch (error) {
      // Any failure (folio, the guard, the parser) returns the engine to the last good bytes before it goes on.
      try {
        await this.restore(this.good);
      } catch {
        // The caller needs the original failure.
      }
      throw error;
    }
  }

  /** Restores only `this.reviewer` after a refusal in `commitSteps` (projection/documentXml/current were never mutated). */
  private async restoreReviewerOnRefusal(reviewer: FolioDocxReviewer): Promise<void> {
    if (reviewer === this.reviewer) {
      this.reviewer = await this.openReviewer(this.current, ASSISTANT);
      this.readCache = undefined;
    }
  }

  private async commitSteps(
    reviewer: FolioDocxReviewer,
    run: (reviewer: FolioDocxReviewer) => string | null,
    scope: CommitScope,
    beforeBlocks: Set<string>,
    adoptOnSuccess = false,
  ): Promise<string | null> {
    const beforeXml = scope.preserves || scope.post ? await documentXml(this.current) : '';
    const revisionsBefore = FolioEngineSession.revisions(this.changesOf(reviewer), scope.preserves && revisionOffsets(beforeXml), scope.preserves);
    for (const revision of revisionsBefore) this.revisionIdsSeen.add(revision.id);
    let refused: string | null;
    try {
      refused = run(reviewer);
    } finally {
      // R5b-B (nit): also when run throws, nothing read before it is served for the changed reviewer.
      if (reviewer === this.reviewer) this.readCache = undefined;
    }
    if (refused) {
      await this.restoreReviewerOnRefusal(reviewer);
      return refused;
    }
    let result = await reviewer.save({ repack: 'refuse' });
    let repack = false;
    if (result.type === 'repackRefused') {
      result = await reviewer.save({ repack: 'allow' });
      repack = true;
    }
    if (reviewer === this.reviewer) this.readCache = undefined;
    // A refusal returns to the bytes before this step (not to the last saved file): earlier steps of the same
    // action (a bulk decision) stay as they are, so what the action reports as done is what the file will hold.
    if (result.type === 'repackRefused') {
      await this.restoreReviewerOnRefusal(reviewer);
      return REPACK_REFUSED;
    }
    const saved = await fromFolioView(new Uint8Array(result.buffer), this.utf16);
    const savedXml = scope.preserves || scope.post ? await documentXml(saved) : '';
    const blocksAfter = this.blocksOf(reviewer).map((block) => block.id);
    const shortened: Shortened[] = [];
    const scopeParagraphs = scope.paragraphs(this.blocksOf(reviewer), beforeBlocks);
    const stableBytes = await this.stableRevisionBytes(saved, revisionsBefore,
      FolioEngineSession.revisions(this.changesOf(reviewer), scope.preserves && revisionOffsets(savedXml), scope.preserves),
      scope.decided && {
        decided: scope.decided,
        sameParagraphs: blocksAfter.length === beforeBlocks.size && blocksAfter.every((id) => beforeBlocks.has(id)),
      },
      shortened,
      scope.onRenumber);
    let bytes = await this.stripSynthesizedTrailingParagraphs(stableBytes, scopeParagraphs, beforeXml || undefined);
    bytes = await this.restoreCommentReferenceRuns(
      bytes,
      beforeXml || undefined,
      bytes === saved && savedXml ? savedXml : undefined,
      scope.decided,
    );
    if (scope.decided && scope.decided.size > 0 && scope.decisionAction) {
      bytes = await this.restoreDroppedComments(
        bytes,
        beforeXml || undefined,
        bytes === saved && savedXml ? savedXml : undefined,
        scope.decided,
        scope.decisionAction,
      );
    }
    if (scope.transform) {
      const zip = await JSZip.loadAsync(bytes);
      const entry = zip.file('word/document.xml');
      if (entry) {
        const xml = decodeXmlBytes(await entry.async('uint8array'), false);
        const changed = scope.transform(beforeXml || await documentXml(this.current), xml);
        if (changed !== xml) {
          zip.file('word/document.xml', declaredAsUtf8(changed));
          bytes = await fromFolioView(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), this.utf16);
        }
      }
    }
    const violation = await describeScopeViolation(this.current, bytes, {
      parts: [...scope.parts, 'word/document.xml'],
      paragraphs: scopeParagraphs,
      repack,
    });
    if (violation) {
      await this.restoreReviewerOnRefusal(reviewer);
      return violation;
    }
    // R2g: the post-condition is read from the saved bytes with our own parser, whatever folio says about its ids.
    const broken = scope.post?.(beforeXml, bytes === saved ? savedXml : await documentXml(bytes));
    if (broken) {
      await this.restoreReviewerOnRefusal(reviewer);
      return broken;
    }
    this.lastSaveRepacked = repack;
    if (bytes !== saved) {
      this.reviewer = await this.openReviewer(bytes, ASSISTANT);
      this.readCache = undefined;
    } else if (reviewer !== this.reviewer) {
      this.reviewer = adoptOnSuccess ? reviewer : await this.openReviewer(bytes, ASSISTANT);
      this.readCache = undefined;
    }
    for (const revision of FolioEngineSession.revisions(this.folioChanges())) this.revisionIdsSeen.add(revision.id);
    this.current = bytes;
    this.pending = false;
    this.recordShortened(shortened);
    await this.rebuild(bytes, undefined, bytes === saved && savedXml ? savedXml : undefined);
    return null;
  }

  /**
   * R5b-G (G2): an insertion that kept its w:id and lost text: the record of its proposal (the kinds and texts a later
   * decision checks, kept in the case file) gets the new text, so the proposal can still be decided, also after reopening.
   */
  private recordShortened(shortened: readonly Shortened[]): void {
    for (const { id, type, before, after } of shortened) {
      for (const [key, meta] of this.changeMeta) {
        const ids = meta.proposalChangeIds ?? [key];
        if (!ids.some((changeId) => /(?:^chg_|:)(\d+)$/.exec(changeId)?.[1] === String(id))) continue;
        const index = meta.proposalRevisions?.findIndex((revision) => revision.kind === type && revision.text === before) ?? -1;
        if (index < 0) continue;
        const proposalRevisions = meta.proposalRevisions!.map((revision, at) => (at === index ? { ...revision, text: after } : revision));
        this.changeMeta.set(key, { ...meta, proposalRevisions });
      }
    }
  }

  /**
   * folio's revisions; R2g: with the offset each one has in the view the step keeps (R or A), read from the bytes,
   * so two identical revisions in one paragraph are told apart by place.
   */
  private static revisions(
    changes: readonly FolioReviewChange[],
    offsets?: Map<string, { rOffset: number; aOffset: number }> | false,
    view?: 'R' | 'A',
  ): RevisionSignature[] {
    return changes.map(({ id, type, text, blockId, author }) => {
      const kind = /insert|moveTo/i.test(String(type)) ? 'ins' : /delet|moveFrom/i.test(String(type)) ? 'del' : undefined;
      const place = offsets && kind ? offsets.get(`${kind}:${id}`) : undefined;
      const offset = place ? (view === 'A' ? place.aOffset : place.rOffset) : undefined;
      return { id, type, text, blockId, author, offset };
    });
  }

  /**
   * R2f (item 1): the saved bytes with every revision that was there before the operation under its earlier w:id and
   * every new one under an id this session never used. The same bytes when folio kept the ids, or when the body has a
   * revision element folio does not list (then a renamed id could meet it).
   */
  private async stableRevisionBytes(
    saved: Uint8Array,
    before: RevisionSignature[],
    after: RevisionSignature[],
    decision: ShortenedInDecision | undefined,
    shortened: Shortened[],
    onRenumber?: (map: Map<number, number>) => void,
  ): Promise<Uint8Array> {
    const map = stableRevisionIds(before, after, this.revisionIdsSeen, decision, shortened);
    if (!map) return saved;
    const zip = await JSZip.loadAsync(saved);
    const entry = zip.file('word/document.xml');
    if (!entry) return saved;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const listed = new Set(after.map((revision) => revision.id));
    if ([...revisionTagIds(xml)].some((id) => !listed.has(id))) return saved;
    onRenumber?.(map);
    zip.file('word/document.xml', declaredAsUtf8(renumberRevisions(xml, map)));
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  /**
   * TC-09: `@stll/folio-core` synthesizes an empty trailing `<w:p/>` in containers whose last flow block is not a
   * paragraph — specifically `<w:tc>` (via `ensureParaIds` / `withImpliedCellParagraphs`) and `<w:body>` (when a
   * document ends with `<w:tbl>` before `<w:sectPr>`). When an operation edits another paragraph in `word/document.xml`,
   * those untouched synthesized empty paragraphs leak into the saved XML and fail `scope-guard`. Strip ONLY those
   * newly synthesized trailing empty `<w:p>` elements from containers that originally did not end in `<w:p>` and are
   * outside `scopeParagraphs`, keeping unrelated containers intact without weakening `scope-guard`.
   */
  private async stripSynthesizedTrailingParagraphs(
    candidate: Uint8Array,
    scopeParagraphs: ReadonlySet<string>,
    preloadedBeforeXml?: string,
  ): Promise<Uint8Array> {
    const beforeXml = preloadedBeforeXml || await documentXml(this.current);
    const beforeContainers = collectFlowContainersOutsideFallback(beforeXml);
    const hasMissingTrailingP =
      (beforeContainers.body !== undefined && lastFlowBlock(beforeContainers.body.children) !== 'paragraph') ||
      beforeContainers.cells.some((tc) => lastFlowBlock(tc.children) !== 'paragraph');
    if (!hasMissingTrailingP) return candidate;

    const zip = await JSZip.loadAsync(candidate);
    const entry = zip.file('word/document.xml');
    if (!entry) return candidate;
    const afterXml = decodeXmlBytes(await entry.async('uint8array'), false);
    const afterContainers = collectFlowContainersOutsideFallback(afterXml);

    const prefixes = w14Prefixes(afterXml);
    const edits: XmlEdit[] = [];
    const maybeStripTrailingEmptyP = (beforeContainer: XmlElementSpan, afterContainer: XmlElementSpan): void => {
      if (lastFlowBlock(beforeContainer.children) === 'paragraph') return;
      const directChildren = afterContainer.children.filter((child) => child.name !== 'w:sectPr');
      const lastDirect = directChildren.at(-1);
      if (!lastDirect || lastDirect.name !== 'w:p') return;
      if (lastDirect.children.length > 0) return;
      if (afterXml.slice(lastDirect.openEnd, lastDirect.closeStart).trim() !== '') return;
      const paraId = w14ParaIdOf(afterXml.slice(lastDirect.start, lastDirect.openEnd), prefixes);
      if (paraId && scopeParagraphs.has(paraId)) return;
      edits.push({ span: lastDirect, replacement: '' });
    };

    if (beforeContainers.body && afterContainers.body) {
      maybeStripTrailingEmptyP(beforeContainers.body, afterContainers.body);
    }
    if (beforeContainers.cells.length === afterContainers.cells.length) {
      for (let i = 0; i < beforeContainers.cells.length; i += 1) {
        maybeStripTrailingEmptyP(beforeContainers.cells[i]!, afterContainers.cells[i]!);
      }
    }
    if (edits.length === 0) return candidate;
    zip.file('word/document.xml', declaredAsUtf8(applyXmlEdits(afterXml, edits)));
    const patched = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return fromFolioView(patched, this.utf16);
  }

  /**
   * Restores pre-existing pure `<w:commentReference>` runs from `beforeXml` when folio rewrote them to its hardcoded
   * `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="..."/></w:r>`.
   */
  private async restoreCommentReferenceRuns(
    candidate: Uint8Array,
    preloadedBeforeXml?: string,
    preloadedAfterXml?: string,
    decided?: ReadonlySet<number>,
  ): Promise<Uint8Array> {
    if (preloadedAfterXml !== undefined && !preloadedAfterXml.includes(FOLIO_COMMENT_REF_PREFIX)) {
      return candidate;
    }
    const zip = await JSZip.loadAsync(candidate);
    const entry = zip.file('word/document.xml');
    if (!entry) return candidate;
    const afterXml = preloadedAfterXml ?? decodeXmlBytes(await entry.async('uint8array'), false);
    if (!afterXml.includes(FOLIO_COMMENT_REF_PREFIX)) return candidate;
    const beforeXml = preloadedBeforeXml || await documentXml(this.current);
    const restored = restoreCommentReferenceRunsXml(beforeXml, afterXml, decided);
    if (restored === afterXml) return candidate;
    zip.file('word/document.xml', declaredAsUtf8(restored));
    const patched = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return fromFolioView(patched, this.utf16);
  }

  /**
   * D15: folio drops a comment when rejecting an insertion or accepting a deletion empties its entire anchored range.
   * Restores every dropped comment's markers in `word/document.xml` (collapsed to a point at the place of the removed
   * text, with the original `commentReference` run kept as a plain run) and restores the comment package parts
   * byte-for-byte from `this.current`. The result is still checked by `describeScopeViolation`, `decisionMismatch`,
   * `foreign-invariant`, and a fresh `FolioDocxReviewer` reload.
   */
  private async restoreDroppedComments(
    candidate: Uint8Array,
    preloadedBeforeXml: string | undefined,
    preloadedAfterXml: string | undefined,
    decided: ReadonlySet<number>,
    action: 'accept' | 'reject',
  ): Promise<Uint8Array> {
    const beforeXml = preloadedBeforeXml || await documentXml(this.current);
    if (!beforeXml.includes('comment')) return candidate;
    const zip = await JSZip.loadAsync(candidate);
    const entry = zip.file('word/document.xml');
    if (!entry) return candidate;
    const afterXml = preloadedAfterXml ?? decodeXmlBytes(await entry.async('uint8array'), false);
    const result = restoreDroppedCommentsXml(beforeXml, afterXml, decided, action);
    const beforeZip = await JSZip.loadAsync(this.current);
    if (!result.restored) {
      // folio's single accept/reject may drop a comment from the comment parts while its markers stay in the text
      // (D15, real contract): the comment parts come back byte for byte when the decision touched none of them.
      let differs = false;
      for (const partName of COMMENT_PARTS) {
        const was = await beforeZip.file(partName)?.async('string');
        const now = await zip.file(partName)?.async('string');
        if (was !== now) differs = true;
      }
      if (!differs) return candidate;
      const commentsBefore = await beforeZip.file('word/comments.xml')?.async('string') ?? '';
      const decidedInComments = [...commentsBefore.matchAll(/<w:(?:ins|del)\b[^>]*\bw:id="(\d+)"/g)].some((match) => decided.has(Number(match[1])));
      if (decidedInComments) return candidate;
    } else {
      zip.file('word/document.xml', declaredAsUtf8(result.xml));
    }
    for (const partName of COMMENT_PARTS) {
      const beforePart = beforeZip.file(partName);
      if (beforePart) {
        const raw = await beforePart.async('uint8array');
        zip.file(partName, raw, { date: beforePart.date, createFolders: false });
      } else if (zip.file(partName)) {
        zip.remove(partName);
      }
    }
    const patched = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return fromFolioView(patched, this.utf16);
  }

  /**
   * R2g: a tracked proposal (review mode) keeps R and every revision that was there; it only adds revisions. In draft
   * mode folio writes the edit directly, so neither holds and only the scope and foreign guards apply.
   */
  private proposalCheck(): Pick<CommitScope, 'preserves' | 'post'> {
    if (this.projection.mode === 'draft') return {};
    return {
      preserves: 'R',
      post: (beforeXml, afterXml) => {
        const mismatch = proposalMismatch(beforeXml, afterXml);
        if (!mismatch) return null;
        if (mismatch === 'R') {
          return 'nie zastosowano: silnik folio zmieniłby przy tej propozycji tekst oryginalny dokumentu (porównano tekst bez nierozstrzygniętych wstawień przed operacją i po niej, odczytany własnym parserem z word/document.xml); dokument się nie zmienił.';
        }
        return `nie zastosowano: silnik folio zmieniłby przy tej propozycji istniejącą zmianę (${KIND_PL[mismatch.kind]} „${mismatch.text}”, ${mismatch.author}), np. łącząc ją z nową (porównano rodzaj, autora, tekst i miejsce każdej nierozstrzygniętej zmiany przed operacją i po niej, odczytane własnym parserem z word/document.xml); dokument się nie zmienił — najpierw rozstrzygnij tamtą zmianę.`;
      },
    };
  }

  /** The operation's paragraphs: the given folio blocks plus every block the operation created. */
  private static touched(ids: readonly string[]) {
    return (blocks: readonly FolioBlock[], before: Set<string>) => {
      const set = new Set(ids);
      for (const block of blocks) if (!before.has(block.id)) set.add(block.id);
      return set;
    };
  }

  /**
   * Break-it 1.2: the last paragraph of a document has no paragraph mark of its own to delete (Word keeps the final mark), so folio
   * deletes the whole last paragraph by tracking the mark of the PREVIOUS paragraph as deleted. That paragraph is then part of the
   * operation: it is returned only for the last block, so the guard still refuses a change of any other paragraph.
   */
  private previousBlockOfLast(blockId: string): string[] {
    const order = this.folioBlocks().map((b) => b.id);
    const idx = order.indexOf(blockId);
    return idx > 0 && idx === order.length - 1 ? [order[idx - 1]!] : [];
  }

  private async restore(bytes: Uint8Array): Promise<void> {
    this.reviewer = await this.openReviewer(bytes, ASSISTANT);
    this.current = bytes;
    this.pending = false;
    await this.rebuild(bytes);
  }

  private batch(operations: unknown[], mode?: 'tracked-changes') {
    return {
      version: 1 as const,
      operations,
      mode: mode ?? (this.projection.mode === 'draft' ? 'direct' : 'tracked-changes'),
      atomic: true,
      existingRevisions: 'refuse-cross-author' as const,
    } as never;
  }

  private static skippedReason(code = 'unknown'): string {
    if (code === 'existingRevisionConflict') {
      return 'nie zastosowano: zakres przecina zmianę innego autora albo leży wewnątrz niej (sprawdził silnik folio, opcja refuse-cross-author); dokument się nie zmienił.';
    }
    return `nie zastosowano: silnik folio odmówił operacji (kod: ${code}); dokument się nie zmienił.`;
  }

  private static skipped(result: { applied: unknown[]; skipped: Array<{ reason?: string }> }): string | null {
    if (result.applied.length > 0) return null;
    return FolioEngineSession.skippedReason(result.skipped[0]?.reason);
  }

  /** Change ids of the projection and every revision folio lists (also a paragraph mark, which the projection hides). */
  private revisionSnapshot(): Set<string> {
    return new Set([...this.changeIds(), ...this.folioChanges().map((change) => `chg_${change.id}`)]);
  }

  private recordChangeMeta(before: Set<string>, meta: ChangeMeta): string[] {
    const added = [...this.changeIds()].filter((id) => !before.has(id));
    // R2d: the proposal's revisions are recorded with it, also the ones only folio lists (an inserted paragraph's
    // mark); a decision later resolves exactly this set.
    const folioOnly = [...this.revisionSnapshot()].filter((id) => !before.has(id) && !added.includes(id));
    const proposalChangeIds = [...added, ...folioOnly];
    const ids = new Set(proposalChangeIds.flatMap((id) => this.revisionIds(id)));
    const proposalRevisions = this.folioChanges()
      .filter((change) => ids.has(change.id))
      .map((change) => ({ kind: String(change.type), text: change.text }));
    const recorded = { ...meta, proposalChangeIds, proposalRevisions };
    for (const id of added) this.changeMeta.set(id, recorded);
    this.applyMetadata();
    return added;
  }

  /** Folio reports a paragraph mark's enclosing text. Refresh it for marks kept in place by an editor save. */
  refreshInsertedMarkMetadata(previous: FolioEngineSession, retainedIds: readonly string[]): void {
    if (retainedIds.length === 0) return;
    const retained = new Set(retainedIds.map(Number));
    const markTexts = (session: FolioEngineSession) => new Map(session.folioChanges()
      .filter((change) => change.type === 'paragraphMarkInserted' && retained.has(change.id))
      .map((change) => [`chg_${change.id}`, change.text]));
    const before = markTexts(previous);
    const after = markTexts(this);
    for (const [id, meta] of this.changeMeta) {
      const updated = meta.proposalRevisions?.map((revision) => {
        if (revision.kind !== 'paragraphMarkInserted') return revision;
        const matching = meta.proposalChangeIds?.filter((target) => before.get(target) === revision.text && after.has(target));
        if (matching?.length !== 1) return revision;
        const text = after.get(matching[0])!;
        return revision.text === text ? revision : { ...revision, text };
      });
      if (updated?.some((revision, index) => revision !== meta.proposalRevisions![index])) {
        this.changeMeta.set(id, { ...meta, proposalRevisions: updated });
      }
    }
  }

  async proposeEdit(command: ValidatedEditCommand): Promise<ApplyResult> {
    const block = this.block(command.anchorId);
    const paragraph = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph;
    const text = paragraph ? getNormalizedParagraphText(paragraph) : this.anchorText(command.anchorId);
    const offsets = block
      ? (paragraph ? mapParagraphOffsets(paragraph, block.text) : (text !== undefined ? mapOffsets(text, block.text) : null))
      : null;
    if (!block || !offsets) {
      return refusal(unpaired(command.anchorId));
    }
    const start = offsets[command.matchStart];
    const end = command.matchEnd > command.matchStart ? offsets[command.matchEnd - 1] + 1 : start;
    const mismatch = rangeMismatch(command.anchorId, 'oldText', command.oldText, block.text, start, end);
    if (mismatch) return refusal(mismatch);
    const before = this.revisionSnapshot();
    // QA R4 F2: deleting the whole text of a body paragraph deletes the paragraph itself (its mark too, as a tracked
    // deletion), so accepting it leaves no empty numbered "3." behind. Table cells keep their paragraph (a cell needs one).
    const wholeParagraph = command.newText === '' && start === 0 && end === block.text.length
      && block.text.trim().length > 0 && /^p_\d+$/.test(command.anchorId) && !this.paragraphCarriesStructure(block.id);
    const refused = await this.commit(command.author, (reviewer) => {
      if (wholeParagraph) {
        return FolioEngineSession.skipped(reviewer.applyDocumentOperations(
          this.batch([{ id: 'edit', type: 'deleteBlock', blockId: block.id }]),
          this.applyOptions(reviewer),
        ));
      }
      const range = this.rangeHandle({ blockId: block.id, text: block.text, startOffset: start, endOffset: end });
      if (!range) return NO_RANGE;
      return FolioEngineSession.skipped(reviewer.applyDocumentOperations(
        this.batch([{ id: 'edit', type: 'replaceRange', range, replace: command.newText }]),
        this.applyOptions(reviewer),
      ));
    }, { parts: [], paragraphs: FolioEngineSession.touched(wholeParagraph ? [block.id, ...this.previousBlockOfLast(block.id)] : [block.id]), ...this.proposalCheck() });
    if (refused) return refusal(refused);
    const added = this.recordChangeMeta(before, {
      reason: command.reason,
      legalBasis: command.legalBasis,
      needsVerification: command.needsVerification,
      detectedCitations: command.detectedCitations,
      verifications: command.verifications,
    });
    this.projection.docRevision += 1;
    const stableId = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph.stableId;
    return {
      status: 'applied',
      changeId: added[0],
      relatedChangeIds: added.slice(1),
      anchorId: command.anchorId,
      ...(stableId ? { stableId } : {}),
      docRevision: this.projection.docRevision,
      needsVerification: command.needsVerification,
      detectedCitations: command.detectedCitations,
      verifications: command.verifications,
    };
  }

  /** The word/styles.xml text of the open package (exported or passive part), when the template has one. */
  private stylesXml(): string | undefined {
    const parts = packageExportParts.get(this.projection) ?? [];
    return [...parts, ...(passiveWordParts.get(this.projection) ?? [])].find((part) => part.file === 'word/styles.xml')?.xml;
  }

  /**
   * QA P0-2: the template's default paragraph style id (`w:default="1"` paragraph style, else a paragraph style with
   * id or name `Normal`), falling back to `Normal`.
   */
  private defaultParagraphStyleId(): string {
    const stylesXml = this.stylesXml();
    let named: string | undefined;
    for (const match of stylesXml?.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g) ?? []) {
      const open = /^<w:style\b[^>]*>/.exec(match[0])?.[0] ?? '';
      if (!/w:type="paragraph"/.test(open)) continue;
      if (/w:default="(?:1|true|on)"/.test(open)) return match[1];
      const name = /<w:name\s+w:val="([^"]+)"/.exec(match[2])?.[1]?.toLowerCase();
      if (!named && (match[1] === 'Normal' || name === 'normal')) named = match[1];
    }
    return named ?? 'Normal';
  }

  /**
   * QA R4 review: a paragraph whose mark or content carries something that lives only there (a section break, a comment
   * range, a bookmark, a field, a note reference) is never deleted as a whole: its text is deleted and the paragraph stays,
   * so accepting the deletion cannot drop a section break or leave a comment or note without its anchor. Unknown: stays.
   */
  private paragraphCarriesStructure(blockId: string): boolean {
    const xml = this.documentXml;
    const prefixes = w14Prefixes(xml);
    const place = documentParagraphPlaces(xml).find((p) => paraIdAt(xml, p.start, prefixes) === blockId.toUpperCase());
    if (!place) return true;
    const paragraph = xml.slice(place.start, place.end);
    // Allow-list (QA R4 review): besides its properties the paragraph may hold only plain runs of text. Anything else
    // (a drawing, a formula, a field, a bookmark, a comment, a content control, hidden text, another revision, a page
    // break, a section break…) means its text is deleted and the paragraph stays.
    const body = paragraph
      .replace(/^<w:p\b[^>]*>/, '').replace(/<\/w:p>$/, '')
      .replace(/<w:pPr\b[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/, '')
      .replace(/<w:rPr\b[\s\S]*?<\/w:rPr>|<w:rPr\b[^>]*\/>/g, (rPr) => (/<w:(?:vanish|specVanish|webHidden)\b/.test(rPr) ? '<HIDDEN/>' : ''));
    for (const tag of body.matchAll(/<(?![/!?])([A-Za-z_][\w.-]*:?[\w.-]*)/g)) {
      if (!/^w:(?:r|t|proofErr|lastRenderedPageBreak|softHyphen|noBreakHyphen|tab)$/.test(tag[1])) return true;
    }
    return false;
  }

  /** The `w:pStyle` of the body paragraph that folio knows as `blockId` (undefined: no explicit style, i.e. default). */
  private paragraphStyleOf(blockId: string): string | undefined {
    const xml = this.documentXml;
    const prefixes = w14Prefixes(xml);
    const place = documentParagraphPlaces(xml).find((p) => paraIdAt(xml, p.start, prefixes) === blockId.toUpperCase());
    if (!place) return undefined;
    return /^<w:p\b[^>]*>\s*<w:pPr\b[^>]*>\s*<w:pStyle\s+w:val="([^"]+)"/.exec(xml.slice(place.start, place.end))?.[1];
  }

  /**
   * Style given by name (`Heading1`) mapped to the template's style id (A14); null when the template has none.
   * `Normal` (also the default when no style was given) keeps folio's inherited formatting only when the neighbour
   * paragraph already has the default paragraph style; after a heading or any other styled paragraph it names the
   * template's default paragraph style, so the new paragraph never silently inherits `Heading1`/`Heading2` (QA P0-2).
   */
  private styleIdFor(style: ValidatedInsertParagraphCommand['style'], neighbourBlockId?: string, styleGiven = true): string | null | undefined {
    if (style === 'Normal') {
      const normal = this.defaultParagraphStyleId();
      const neighbour = neighbourBlockId ? this.paragraphStyleOf(neighbourBlockId) : undefined;
      // QA R4 (real contracts): after a body style of the template ("Ustep", "Tekst umowy") the new clause keeps that
      // style (justification, indents); only after a heading or title it gets the default paragraph style (QA P0-2).
      // An explicit "Normal" also leaves a list (ListParagraph); an omitted style stays in it.
      const leaves = this.isHeadingLikeStyle(neighbour ?? '') || (styleGiven && /^listparagraph$/i.test(neighbour ?? ''));
      if (neighbour === undefined || neighbour === normal || !leaves) return undefined;
      return normal;
    }
    const names: Record<string, string> = { Heading1: 'heading1', Heading2: 'heading2', ListParagraph: 'listparagraph' };
    const stylesXml = this.stylesXml();
    if (stylesXml) {
      const matched = this.findParagraphStyleInXml(stylesXml, style, names[style]);
      if (matched) return matched;
    }
    return style;
  }

  /** A heading or title style of the template: it has an outline level, or its name or id says heading/title (also by basedOn). */
  private isHeadingLikeStyle(styleId: string, depth = 0): boolean {
    if (/^(?:heading|title|subtitle|nag(?:ł|l)?(?:o|ó)wek|tytu(?:ł|l))/i.test(styleId)) return true;
    const stylesXml = this.stylesXml();
    if (!stylesXml || depth > 4) return false;
    const escaped = styleId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const def = new RegExp(`<w:style\\b[^>]*w:styleId="${escaped}"[^>]*>([\\s\\S]*?)</w:style>`).exec(stylesXml)?.[1];
    if (!def) return false;
    if (/<w:outlineLvl\b/.test(def)) return true;
    const name = /<w:name\s+w:val="([^"]+)"/.exec(def)?.[1] ?? '';
    if (/^(?:heading|title|subtitle|nag(?:ł|l)?(?:o|ó)wek|tytu(?:ł|l))/i.test(name)) return true;
    const basedOn = /<w:basedOn\s+w:val="([^"]+)"/.exec(def)?.[1];
    return basedOn ? this.isHeadingLikeStyle(basedOn, depth + 1) : false;
  }

  private findParagraphStyleInXml(stylesXml: string, style: string, normalizedName: string): string | undefined {
    for (const match of stylesXml.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g)) {
      if (/w:type="(?!paragraph")[^"]+"/.test(match[0])) continue;
      const name = /<w:name\s+w:val="([^"]+)"/.exec(match[2])?.[1]?.toLowerCase().replace(/\s+/g, '');
      if (name === normalizedName || match[1].toLowerCase() === style.toLowerCase()) return match[1];
    }
    return undefined;
  }

  /**
   * QA R2 P0-2 footnote: LibreOffice templates often lack a `ListParagraph` style definition in `word/styles.xml`,
   * causing folio's `insertAfterBlock` to fail with `missingStyle` (unlike headings, folio does not synthesize it).
   * Injects a standard OOXML `ListParagraph` definition into an isolated copy of `word/styles.xml` before commit;
   * `word/styles.xml` is already in the allowed scope for styled paragraph inserts and all invariants still run.
   */
  private async ensureListParagraphStyleBytes(bytes: Uint8Array): Promise<Uint8Array | undefined> {
    const zip = await JSZip.loadAsync(bytes);
    const entry = zip.file('word/styles.xml');
    if (!entry) return undefined;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    if (this.findParagraphStyleInXml(xml, 'ListParagraph', 'listparagraph')) return undefined;
    const closeIdx = xml.lastIndexOf('</w:styles>');
    if (closeIdx < 0) return undefined;
    const baseStyle = escapeXml(this.defaultParagraphStyleId());
    const styleDef = `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="${baseStyle}"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>`;
    zip.file('word/styles.xml', declaredAsUtf8(`${xml.slice(0, closeIdx)}${styleDef}${xml.slice(closeIdx)}`));
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  /** The body paragraph right after the table `tbl_N` (folio inserts before it), or null when the table ends the body. */
  /**
   * The folio block of the paragraph that stands right after the table `tbl_N` as a direct child of w:body (folio
   * inserts before it). Undefined when the next body element is not a paragraph (a content control, sectPr, a table).
   */
  private blockAfterTable(tableId: string): { id: string; text: string } | undefined {
    const xml = this.documentXml;
    const cell = documentParagraphPlaces(xml).find((place) => place.anchorId.startsWith(`${tableId}.`));
    const body = indexXmlElements(xml).find((e) => e.name === 'w:document')?.children.find((e) => e.name === 'w:body');
    const children = body?.children ?? [];
    const at = cell ? children.findIndex((e) => e.name === 'w:tbl' && e.start <= cell.start && cell.start < e.end) : -1;
    const next = at >= 0 ? children[at + 1] : undefined;
    const id = next?.name === 'w:p' ? paraIdAt(xml, next.start) : undefined;
    const block = id ? this.folioBlocks().find((b) => b.id.toUpperCase() === id) : undefined;
    return block && typeof block.text === 'string' ? { id: block.id, text: block.text } : undefined;
  }

  async proposeInsertParagraph(command: ValidatedInsertParagraphCommand): Promise<ApplyResult> {
    const afterTable = /^tbl_\d+$/.test(command.afterAnchorId);
    const beforeBlock = afterTable ? this.blockAfterTable(command.afterAnchorId) : undefined;
    if (afterTable && !beforeBlock) {
      return refusal(`nie zastosowano: bezpośrednio po tabeli ${command.afterAnchorId} nie stoi zwykły akapit treści głównej (sprawdzono element po tabeli w word/document.xml), a silnik folio wstawia nowy akapit tylko przed albo po akapicie; dokument się nie zmienił.`);
    }
    const block = beforeBlock ?? this.block(command.afterAnchorId);
    if (!block) {
      return refusal(unpaired(command.afterAnchorId));
    }
    const before = this.revisionSnapshot();
    const blocksBefore = new Set(this.folioBlocks().map((b) => b.id));
    const styleId = this.styleIdFor(command.style, block.id, command.styleGiven !== false);
    const preparedBytes = command.style === 'ListParagraph' && styleId === 'ListParagraph'
      ? await this.ensureListParagraphStyleBytes(this.current)
      : undefined;
    let refused = await this.commit(command.author, (reviewer) => FolioEngineSession.skipped(reviewer.applyDocumentOperations(
      this.batch([{
        id: 'insert',
        type: beforeBlock ? 'insertBeforeBlock' : 'insertAfterBlock',
        blockId: block.id,
        text: command.text,
        lineBreakMode: 'inline',
        inheritFormatting: true,
        ...(styleId !== undefined ? { styleId } : {}),
      }]),
      { undefinedReferences: 'refuse' },
    )), {
      // A style given by name may be missing from the template; folio (or ensureListParagraphStyleBytes) adds its definition to styles.xml.
      parts: styleId !== undefined ? ['word/styles.xml'] : [],
      paragraphs: FolioEngineSession.touched([block.id]),
      ...this.proposalCheck(),
      transform: (beforeXml, afterXml) => inheritRunFormatting(beforeXml, afterXml, block.id, command.text, this.defaultParagraphStyleId()),
    }, preparedBytes);
    if (refused && !beforeBlock && this.projection.mode === 'review' && refused.includes('pendingParagraphPropertyChange')) {
      const carried = await this.proposeInsertAfterPendingStyledTail(block, command, styleId, before, blocksBefore, preparedBytes);
      if (carried === null) {
        refused = null;
      } else if (carried !== 'skip') {
        return refusal(carried);
      }
    }
    if (refused) return refusal(refused);
    const created = this.folioBlocks().find((b) => !blocksBefore.has(b.id) && b.text === command.text)
      ?? this.folioBlocks().find((b) => !blocksBefore.has(b.id));
    const anchorId = created ? [...this.anchorBlocks].find(([, id]) => id === created.id)?.[0] : undefined;
    const meta = {
      reason: command.reason,
      legalBasis: command.legalBasis,
      needsVerification: command.needsVerification,
      detectedCitations: command.detectedCitations,
      verifications: command.verifications,
    };
    const added = this.recordChangeMeta(before, meta);
    this.projection.docRevision += 1;
    const stableId = anchorId ? findParagraphByAnchor(this.projection.blocks, anchorId)?.paragraph.stableId : undefined;
    return {
      status: 'applied',
      changeId: added[0],
      relatedChangeIds: added.slice(1),
      anchorId,
      ...(stableId ? { stableId } : {}),
      docRevision: this.projection.docRevision,
      needsVerification: command.needsVerification,
      detectedCitations: command.detectedCitations,
      verifications: command.verifications,
    };
  }

  /**
   * When an AI assistant appends a styled paragraph (e.g. Heading1) at the very end of the body in review mode,
   * folio records the pre-insertion paragraph properties in `<w:pPrChange>` on that tail paragraph so rejecting
   * it restores the original paragraph's style. If the assistant immediately appends another paragraph after it,
   * folio refuses (`pendingParagraphPropertyChange`) because the tail's mark takeover cannot move an existing
   * `<w:pPrChange>`.
   *
   * When strict preconditions hold (same-author newly inserted tail paragraph, zero foreign revisions), this
   * helper safely carries the saved original `<w:pPr>` forward onto the new final paragraph (or drops it when
   * the new final paragraph already matches the original `<w:pPr>`), and verifies the result through all
   * TropWord invariants (`describeScopeViolation`, `proposalMismatch`, `openReviewer`).
   */
  private async proposeInsertAfterPendingStyledTail(
    block: { id: string; text: string },
    command: ValidatedInsertParagraphCommand,
    styleId: string | null | undefined,
    _before: Set<string>,
    blocksBefore: Set<string>,
    preparedBytes?: Uint8Array,
  ): Promise<null | 'skip' | string> {
    const beforeXml = await documentXml(this.current);
    const body = indexXmlElements(beforeXml).find((e) => e.name === 'w:document')?.children.find((e) => e.name === 'w:body');
    const flowChildren = (body?.children ?? []).filter((e) => e.name !== 'w:sectPr');
    const lastP = flowChildren.at(-1);
    const prevP = flowChildren.length >= 2 ? flowChildren.at(-2) : undefined;
    if (!lastP || lastP.name !== 'w:p' || !prevP || prevP.name !== 'w:p') return 'skip';
    const lastParaId = paraIdAt(beforeXml, lastP.start);
    if (!lastParaId || lastParaId !== block.id.toUpperCase()) return 'skip';

    // Confirm the preceding paragraph carries an inserted paragraph break by command.author
    // (proving `lastP` itself is a newly inserted paragraph, not a pre-existing paragraph edited in place).
    const prevPPr = prevP.children.find((c) => c.name === 'w:pPr');
    const prevRPr = prevPPr?.children.find((c) => c.name === 'w:rPr');
    const prevBreakIns = prevRPr?.children.find((c) => c.name === 'w:ins');
    if (!prevBreakIns) return 'skip';
    if (xmlAttribute(beforeXml.slice(prevBreakIns.start, prevBreakIns.openEnd), 'w:author') !== command.author) {
      return 'skip';
    }

    // Confirm zero foreign revisions anywhere in `lastP`.
    const lastPXml = beforeXml.slice(lastP.start, lastP.end);
    for (const tagMatch of lastPXml.matchAll(/<w:(?:ins|del|pPrChange|rPrChange|moveFrom|moveTo)\b[^>]*>/g)) {
      if (xmlAttribute(tagMatch[0], 'w:author') !== command.author) return 'skip';
    }

    // Extract the single same-author <w:pPrChange> inside `lastP`'s <w:pPr>.
    const lastPPr = lastP.children.find((c) => c.name === 'w:pPr');
    const pPrChange = lastPPr?.children.find((c) => c.name === 'w:pPrChange');
    if (!lastPPr || !pPrChange) return 'skip';
    const pPrChangeOpenTag = beforeXml.slice(pPrChange.start, pPrChange.openEnd);
    const movedChangeId = xmlAttribute(pPrChangeOpenTag, 'w:id');
    const movedAuthor = xmlAttribute(pPrChangeOpenTag, 'w:author');
    const movedDate = xmlAttribute(pPrChangeOpenTag, 'w:date');
    if (!movedChangeId || movedAuthor !== command.author) return 'skip';
    const savedOriginalPPr = beforeXml.slice(pPrChange.openEnd, pPrChange.closeStart).trim();
    if (!/^<w:pPr(?:\s[^>]*)?(?:\/>|>[\s\S]*<\/w:pPr>)$/.test(savedOriginalPPr)) return 'skip';

    // 1. Prepare an isolated copy with ONLY that <w:pPrChange> removed from `lastP`.
    const prepXml = beforeXml.slice(0, pPrChange.start) + beforeXml.slice(pPrChange.end);
    const prepZip = await JSZip.loadAsync(preparedBytes ?? this.current);
    prepZip.file('word/document.xml', declaredAsUtf8(prepXml));
    const prepBytes = await prepZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    // 2. Run Folio's native insertAfterBlock on the isolated copy.
    const isoReviewer = await this.openReviewer(prepBytes, command.author);
    const isoRefused = FolioEngineSession.skipped(isoReviewer.applyDocumentOperations(
      this.batch([{
        id: 'insert',
        type: 'insertAfterBlock',
        blockId: block.id,
        text: command.text,
        lineBreakMode: 'inline',
        inheritFormatting: styleId === undefined,
        ...(styleId !== undefined ? { styleId } : {}),
      }]),
      { undefinedReferences: 'refuse' },
    ));
    if (isoRefused) return 'skip';

    let savedRes = await isoReviewer.save({ repack: 'refuse' });
    let repack = false;
    if (savedRes.type === 'repackRefused') {
      savedRes = await isoReviewer.save({ repack: 'allow' });
      repack = true;
    }
    if (savedRes.type === 'repackRefused') return REPACK_REFUSED;
    const rawSaved = await fromFolioView(new Uint8Array(savedRes.buffer), this.utf16);

    // 3. Re-anchor the carried-over original <w:pPr> onto the new final paragraph (or drop if already matching).
    const savedXml = await documentXml(rawSaved);
    const savedBody = indexXmlElements(savedXml).find((e) => e.name === 'w:document')?.children.find((e) => e.name === 'w:body');
    const newTailP = (savedBody?.children ?? []).filter((e) => e.name !== 'w:sectPr').at(-1);
    if (!newTailP || newTailP.name !== 'w:p') return 'skip';
    const newTailParaId = paraIdAt(savedXml, newTailP.start);
    if (!newTailParaId || blocksBefore.has(newTailParaId)) return 'skip';

    const defaultStyleId = this.defaultParagraphStyleId();
    const normalizePPr = (pPrXml: string): string => {
      // QA P0-2: `w:bidi w:val="0"` and an empty mark `w:rPr` are the defaults; they are not a paragraph property change.
      const compact = pPrXml.replace(/>\s+</g, '><').trim()
        .replace(/<w:bidi\s+w:val="(?:0|false|off)"\s*\/>/g, '')
        .replace(/<w:rPr\s*\/>|<w:rPr><\/w:rPr>/g, '')
        .replace(/^<w:pPr><\/w:pPr>$/, '<w:pPr/>');
      if (
        compact === '<w:pPr/>' ||
        compact === '<w:pPr></w:pPr>' ||
        compact === `<w:pPr><w:pStyle w:val="${defaultStyleId}"/></w:pPr>` ||
        compact === '<w:pPr><w:pStyle w:val="Normal"/></w:pPr>'
      ) {
        return '<w:pPr/>';
      }
      return compact;
    };

    const newPPr = newTailP.children.find((c) => c.name === 'w:pPr');
    const newGeneratedChange = newPPr?.children.find((c) => c.name === 'w:pPrChange');
    const strippedNewPPr = (newPPr
      ? (newGeneratedChange
        ? savedXml.slice(newPPr.start, newGeneratedChange.start) + savedXml.slice(newGeneratedChange.end, newPPr.end)
        : savedXml.slice(newPPr.start, newPPr.end))
      : '<w:pPr/>')
      // QA P0-2: folio may record a no-op mark run property change (empty before, empty after) on the new tail; it
      // changes nothing visible and would block the next insert after this paragraph, so it is not carried over.
      .replace(/<w:rPr>\s*<w:rPrChange\b[^>]*>\s*(?:<w:rPr\s*\/>|<w:rPr>\s*<\/w:rPr>)\s*<\/w:rPrChange>\s*<\/w:rPr>/g, '<w:rPr/>');

    const needsCarriedChange = normalizePPr(strippedNewPPr) !== normalizePPr(savedOriginalPPr);
    const maxUsedId = Math.max(
      Number(movedChangeId) || 0,
      ...[...revisionTagIds(savedXml)],
      ...this.revisionIdsSeen,
    );
    const carriedChangeId = String(maxUsedId + 1);
    const carriedTag = needsCarriedChange
      ? `<w:pPrChange w:id="${escapeXml(carriedChangeId)}" w:author="${escapeXml(movedAuthor)}"${movedDate ? ` w:date="${escapeXml(movedDate)}"` : ''}>${savedOriginalPPr}</w:pPrChange>`
      : '';

    let patchedXml = savedXml;
    if (newPPr) {
      let nextPPr = strippedNewPPr;
      if (needsCarriedChange) {
        nextPPr = nextPPr.endsWith('/>')
          ? `<w:pPr>${carriedTag}</w:pPr>`
          : `${nextPPr.slice(0, -'</w:pPr>'.length)}${carriedTag}</w:pPr>`;
      }
      patchedXml = savedXml.slice(0, newPPr.start) + nextPPr + savedXml.slice(newPPr.end);
    } else if (needsCarriedChange) {
      patchedXml = savedXml.slice(0, newTailP.openEnd) + `<w:pPr>${carriedTag}</w:pPr>` + savedXml.slice(newTailP.openEnd);
    }

    const outZip = await JSZip.loadAsync(rawSaved);
    outZip.file('word/document.xml', declaredAsUtf8(patchedXml));
    const candidateBytes = await outZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    // 4. Verify all TropWord invariants before committing.
    const verifiedReviewer = await this.openReviewer(candidateBytes, ASSISTANT);
    const scopeParagraphs = FolioEngineSession.touched([block.id])(this.blocksOf(verifiedReviewer), blocksBefore);
    const finalBytes = await this.stripSynthesizedTrailingParagraphs(candidateBytes, scopeParagraphs, beforeXml);
    const violation = await describeScopeViolation(this.current, finalBytes, {
      parts: [...(styleId !== undefined ? ['word/styles.xml'] : []), 'word/document.xml'],
      paragraphs: scopeParagraphs,
      repack,
    });
    if (violation) return violation;

    const finalXml = finalBytes === candidateBytes ? patchedXml : await documentXml(finalBytes);
    const check = this.proposalCheck();
    const broken = check.post?.(beforeXml, finalXml);
    if (broken) return broken;

    // 5. Commit and update changeMeta for the moved <w:pPrChange>.
    this.reviewer = finalBytes === candidateBytes ? verifiedReviewer : await this.openReviewer(finalBytes, ASSISTANT);
    this.readCache = undefined;
    this.lastSaveRepacked = repack;
    for (const revision of FolioEngineSession.revisions(this.folioChanges())) this.revisionIdsSeen.add(revision.id);
    this.current = finalBytes;
    this.pending = false;

    const movedKey = `chg_${movedChangeId}`;
    for (const [key, meta] of [...this.changeMeta]) {
      if (!meta.proposalChangeIds?.includes(movedKey)) continue;
      const nextIds = meta.proposalChangeIds.filter((id) => id !== movedKey);
      let nextRevs = meta.proposalRevisions;
      if (nextRevs) {
        nextRevs = [...nextRevs];
        const idx = nextRevs.findIndex((r) => r.kind === 'paragraphPropertiesChanged');
        if (idx >= 0) nextRevs.splice(idx, 1);
      }
      this.changeMeta.set(key, {
        ...meta,
        proposalChangeIds: nextIds,
        ...(nextRevs ? { proposalRevisions: nextRevs } : {}),
      });
    }

    await this.rebuild(finalBytes, undefined, finalXml);
    return null;
  }

  private folioComment(commentId: string): FolioReviewComment | undefined {
    const thread = this.projection.comments.find((candidate) => candidate.id === commentId);
    const ooxml = thread?.ooxmlId ?? commentId.replace(/^c_/, '');
    return this.folioComments().find((comment) => String(comment.id) === ooxml);
  }

  async proposeComment(command: ValidatedCommentCommand): Promise<ApplyResult> {
    const commentMeta = {
      quote: command.quote,
      category: command.category,
      legalBasis: command.legalBasis,
      needsVerification: command.needsVerification,
      detectedCitations: command.detectedCitations,
      verifications: command.verifications,
    };
    const idsBefore = new Set(this.folioComments().flatMap((c) => [c.id, ...c.replies.map((r) => r.id)]));
    if (command.replyToCommentId) {
      const parent = this.folioComment(command.replyToCommentId);
      if (!parent) return refusal(`nie zastosowano: w dokumencie nie ma wątku ${command.replyToCommentId} (sprawdzono komentarze silnika folio).`);
      const parentBlock = parent.blockId ? [parent.blockId] : [];
      const refused = await this.commit(command.author, (reviewer) => {
        const target = reviewer.getComments().find((comment) => comment.id === parent.id);
        const reply = target && reviewer.replyTo(target, { text: command.body, author: command.author, initials: command.author.slice(0, 1) });
        return reply ? null : `nie zastosowano: silnik folio nie dodał odpowiedzi w wątku ${command.replyToCommentId} (replyTo nie zwrócił odpowiedzi); dokument się nie zmienił.`;
      }, { parts: COMMENT_PARTS, paragraphs: FolioEngineSession.touched(parentBlock) });
      if (refused) return refusal(refused);
      const replyId = this.folioComments().flatMap((c) => c.replies.map((r) => r.id)).find((id) => !idsBefore.has(id));
      const threadId = this.projection.comments.find((thread) => thread.ooxmlId === String(parent.id))?.id ?? `c_${parent.id}`;
      const parentMeta = this.commentMeta.get(threadId);
      if (replyId !== undefined) {
        const replyMeta = { legalBasis: command.legalBasis, needsVerification: command.needsVerification, detectedCitations: command.detectedCitations, verifications: command.verifications };
        this.commentMeta.set(`c_${replyId}`, { ...commentMeta, replies: undefined });
        if (parentMeta) parentMeta.replies = { ...(parentMeta.replies ?? {}), [`c_${replyId}`]: replyMeta };
      }
      this.applyMetadata();
      this.projection.docRevision += 1;
      const replyStableId = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph.stableId;
      return {
        status: 'applied',
        commentId: replyId !== undefined ? `c_${replyId}` : undefined,
        anchorId: command.anchorId,
        ...(replyStableId ? { stableId: replyStableId } : {}),
        docRevision: this.projection.docRevision,
        needsVerification: command.needsVerification,
        detectedCitations: command.detectedCitations,
        verifications: command.verifications,
      };
    }
    const block = this.block(command.anchorId);
    const paragraph = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph;
    const text = paragraph ? getNormalizedParagraphText(paragraph) : this.anchorText(command.anchorId);
    const quoteHits = text !== undefined ? findAllOccurrences(text, command.quote) : [];
    const at = paragraph
      ? (quoteHits.find((idx) => !rangeOverlapsHiddenSegment(paragraph, idx, idx + command.quote.length)) ?? -1)
      : (quoteHits[0] ?? -1);
    const offsets = block && at >= 0
      ? (paragraph ? mapParagraphOffsets(paragraph, block.text) : (text !== undefined ? mapOffsets(text, block.text) : null))
      : null;
    if (!block || !offsets) {
      return refusal(unpaired(command.anchorId));
    }
    const start = offsets[at];
    const end = command.quote.length ? offsets[at + command.quote.length - 1] + 1 : start;
    const mismatch = rangeMismatch(command.anchorId, 'quote', command.quote, block.text, start, end);
    if (mismatch) return refusal(mismatch);
    const refused = await this.commit(command.author, (reviewer) => {
      const range = this.rangeHandle({ blockId: block.id, text: block.text, startOffset: start, endOffset: end });
      if (!range) return NO_RANGE;
      return FolioEngineSession.skipped(reviewer.applyDocumentOperations(
        this.batch([{ id: 'comment', type: 'commentOnRange', range, comment: { text: command.body } }], 'tracked-changes'),
        { undefinedReferences: 'refuse' },
      ));
    }, { parts: COMMENT_PARTS, paragraphs: FolioEngineSession.touched([block.id]) });
    if (refused) return refusal(refused);
    const created = this.folioComments().find((comment) => !idsBefore.has(comment.id));
    const commentId = created ? `c_${created.id}` : undefined;
    if (commentId) this.commentMeta.set(commentId, commentMeta);
    this.applyMetadata();
    this.projection.docRevision += 1;
    const stableId = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph.stableId;
    return {
      status: 'applied',
      commentId,
      anchorId: command.anchorId,
      ...(stableId ? { stableId } : {}),
      docRevision: this.projection.docRevision,
      needsVerification: command.needsVerification,
      detectedCitations: command.detectedCitations,
      verifications: command.verifications,
    };
  }

  private async restoreSnapshot(bytes: Uint8Array, state: SavedState): Promise<void> {
    this.projection.docRevision = state.docRevision;
    this.projection.mode = state.mode;
    this.projection.lastCheckpointAt = state.lastCheckpointAt;
    this.changeMeta = new Map(state.changeMeta);
    this.commentMeta = new Map(state.commentMeta);
    this.resolved = new Map(state.resolved);
    await this.restore(bytes);
  }

  /**
   * D18: applies a validated batch of edits, paragraph inserts, and comments/replies in ONE folio commit
   * (`applyDocumentOperations` with `atomic: true` + any `replyTo` calls before a single `save()`), falling back
   * to sequential per-step commits only for the rare `pendingParagraphPropertyChange` styled-tail insert case.
   * All-or-nothing: any failure leaves the session on exact pre-batch bytes and metadata; bumps `docRevision` by +1.
   */
  async proposeBatch(steps: readonly ValidatedBatchStep[]): Promise<BatchSessionOutcome> {
    return this.proposeBatchInternal(steps, true);
  }

  private async proposeBatchInternal(
    steps: readonly ValidatedBatchStep[],
    allowBisect: boolean,
  ): Promise<BatchSessionOutcome> {
    type PreparedEdit = {
      kind: 'edit';
      step: Extract<ValidatedBatchStep, { tool: 'propose_edit' }>;
      opId: string;
      blockId: string;
      preStableId?: string;
      wholeParagraph: boolean;
      prevLastBlockId?: string;
      touched: string[];
      folioOp: Record<string, unknown>;
    };
    type PreparedInsert = {
      kind: 'insert';
      step: Extract<ValidatedBatchStep, { tool: 'propose_insert_paragraph' }>;
      opId: string;
      blockId: string;
      afterTable: boolean;
      styleId: string | null | undefined;
      needsListParagraphStyle: boolean;
      touched: string[];
      folioOp: Record<string, unknown>;
    };
    type PreparedCommentNew = {
      kind: 'comment_new';
      step: Extract<ValidatedBatchStep, { tool: 'propose_comment' }>;
      opId: string;
      blockId: string;
      preStableId?: string;
      touched: string[];
      folioOp: Record<string, unknown>;
    };
    type PreparedCommentReply = {
      kind: 'comment_reply';
      step: Extract<ValidatedBatchStep, { tool: 'propose_comment' }>;
      parentId: number;
      parentBlockId?: string;
      preStableId?: string;
      touched: string[];
    };
    type PreparedStep = PreparedEdit | PreparedInsert | PreparedCommentNew | PreparedCommentReply;

    const prepared: PreparedStep[] = [];
    const preErrors: Array<{ index: number; stepId: string; reason: string }> = [];

    for (const step of steps) {
      if (step.tool === 'propose_edit') {
        const { command } = step;
        const block = this.block(command.anchorId);
        const paragraph = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph;
        const text = paragraph ? getNormalizedParagraphText(paragraph) : this.anchorText(command.anchorId);
        const offsets = block
          ? (paragraph ? mapParagraphOffsets(paragraph, block.text) : (text !== undefined ? mapOffsets(text, block.text) : null))
          : null;
        if (!block || !offsets) {
          preErrors.push({ index: step.index, stepId: step.stepId, reason: unpaired(command.anchorId) });
          continue;
        }
        const start = offsets[command.matchStart];
        const end = command.matchEnd > command.matchStart ? offsets[command.matchEnd - 1] + 1 : start;
        const mismatch = rangeMismatch(command.anchorId, 'oldText', command.oldText, block.text, start, end);
        if (mismatch) {
          preErrors.push({ index: step.index, stepId: step.stepId, reason: mismatch });
          continue;
        }
        const wholeParagraph = command.newText === '' && start === 0 && end === block.text.length
          && block.text.trim().length > 0 && /^p_\d+$/.test(command.anchorId) && !this.paragraphCarriesStructure(block.id);
        const opId = `step_${step.index}`;
        let folioOp: Record<string, unknown>;
        if (wholeParagraph) {
          folioOp = { id: opId, type: 'deleteBlock', blockId: block.id };
        } else {
          const range = this.rangeHandle({ blockId: block.id, text: block.text, startOffset: start, endOffset: end });
          if (!range) {
            preErrors.push({ index: step.index, stepId: step.stepId, reason: NO_RANGE });
            continue;
          }
          folioOp = { id: opId, type: 'replaceRange', range, replace: command.newText };
        }
        const prevLast = wholeParagraph ? this.previousBlockOfLast(block.id) : [];
        prepared.push({
          kind: 'edit',
          step,
          opId,
          blockId: block.id,
          preStableId: paragraph?.stableId,
          wholeParagraph,
          prevLastBlockId: prevLast[0],
          touched: [block.id, ...prevLast],
          folioOp,
        });
      } else if (step.tool === 'propose_insert_paragraph') {
        const { command } = step;
        const afterTable = /^tbl_\d+$/.test(command.afterAnchorId);
        const beforeBlock = afterTable ? this.blockAfterTable(command.afterAnchorId) : undefined;
        if (afterTable && !beforeBlock) {
          preErrors.push({
            index: step.index,
            stepId: step.stepId,
            reason: `nie zastosowano: bezpośrednio po tabeli ${command.afterAnchorId} nie stoi zwykły akapit treści głównej (sprawdzono element po tabeli w word/document.xml), a silnik folio wstawia nowy akapit tylko przed albo po akapicie; dokument się nie zmienił.`,
          });
          continue;
        }
        const block = beforeBlock ?? this.block(command.afterAnchorId);
        if (!block) {
          preErrors.push({ index: step.index, stepId: step.stepId, reason: unpaired(command.afterAnchorId) });
          continue;
        }
        const styleId = this.styleIdFor(command.style, block.id, command.styleGiven !== false);
        const opId = `step_${step.index}`;
        prepared.push({
          kind: 'insert',
          step,
          opId,
          blockId: block.id,
          afterTable,
          styleId,
          needsListParagraphStyle: command.style === 'ListParagraph' && styleId === 'ListParagraph',
          touched: [block.id],
          folioOp: {
            id: opId,
            type: beforeBlock ? 'insertBeforeBlock' : 'insertAfterBlock',
            blockId: block.id,
            text: command.text,
            lineBreakMode: 'inline',
            inheritFormatting: true,
            ...(styleId !== undefined ? { styleId } : {}),
          },
        });
      } else {
        const { command } = step;
        if (command.replyToCommentId) {
          const parent = this.folioComment(command.replyToCommentId);
          if (!parent) {
            preErrors.push({
              index: step.index,
              stepId: step.stepId,
              reason: `nie zastosowano: w dokumencie nie ma wątku ${command.replyToCommentId} (sprawdzono komentarze silnika folio).`,
            });
            continue;
          }
          const preStableId = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph.stableId;
          prepared.push({
            kind: 'comment_reply',
            step,
            parentId: parent.id,
            parentBlockId: parent.blockId ?? undefined,
            preStableId,
            touched: parent.blockId ? [parent.blockId] : [],
          });
        } else {
          const block = this.block(command.anchorId);
          const paragraph = findParagraphByAnchor(this.projection.blocks, command.anchorId)?.paragraph;
          const text = paragraph ? getNormalizedParagraphText(paragraph) : this.anchorText(command.anchorId);
          const quoteHits = text !== undefined ? findAllOccurrences(text, command.quote) : [];
          const at = paragraph
            ? (quoteHits.find((idx) => !rangeOverlapsHiddenSegment(paragraph, idx, idx + command.quote.length)) ?? -1)
            : (quoteHits[0] ?? -1);
          const offsets = block && at >= 0
            ? (paragraph ? mapParagraphOffsets(paragraph, block.text) : (text !== undefined ? mapOffsets(text, block.text) : null))
            : null;
          if (!block || !offsets) {
            preErrors.push({ index: step.index, stepId: step.stepId, reason: unpaired(command.anchorId) });
            continue;
          }
          const start = offsets[at];
          const end = command.quote.length ? offsets[at + command.quote.length - 1] + 1 : start;
          const mismatch = rangeMismatch(command.anchorId, 'quote', command.quote, block.text, start, end);
          if (mismatch) {
            preErrors.push({ index: step.index, stepId: step.stepId, reason: mismatch });
            continue;
          }
          const range = this.rangeHandle({ blockId: block.id, text: block.text, startOffset: start, endOffset: end });
          if (!range) {
            preErrors.push({ index: step.index, stepId: step.stepId, reason: NO_RANGE });
            continue;
          }
          const opId = `step_${step.index}`;
          prepared.push({
            kind: 'comment_new',
            step,
            opId,
            blockId: block.id,
            preStableId: paragraph?.stableId,
            touched: [block.id],
            folioOp: { id: opId, type: 'commentOnRange', range, comment: { text: command.body } },
          });
        }
      }
    }

    if (preErrors.length > 0) {
      return { status: 'rejected', reason: preErrors[0]!.reason, stepErrors: preErrors };
    }

    // D18 Major 2(b) safety net: deleting the whole last paragraph also claims the previous paragraph's mark
    // (`prevLastBlockId`). Refuse before mutating `reviewer` if any insert (or other step) targets that same block.
    const prevLastOwners = new Map<string, PreparedEdit>();
    for (const p of prepared) {
      if (p.kind === 'edit' && p.prevLastBlockId) prevLastOwners.set(p.prevLastBlockId, p);
    }
    if (prevLastOwners.size > 0) {
      const collisionErrors: Array<{ index: number; stepId: string; reason: string }> = [];
      for (const p of prepared) {
        const targetBlockId = p.kind === 'comment_reply' ? p.parentBlockId : p.blockId;
        if (!targetBlockId) continue;
        const owner = prevLastOwners.get(targetBlockId);
        if (!owner || owner === p) continue;
        const anchor = [...this.anchorBlocks].find(([, id]) => id === targetBlockId)?.[0] ?? targetBlockId;
        const label = findParagraphByAnchor(this.projection.blocks, anchor)?.paragraph.stableId ?? anchor;
        const ordered = [owner.step, p.step].sort((a, b) => a.index - b.index);
        const reason = `nie zastosowano: kroki „${ordered[0]!.stepId}” i „${ordered[1]!.stepId}” dotyczą tego samego akapitu ${label} (usunięcie całego ostatniego akapitu obejmuje także znak poprzedniego akapitu); w jednej partii dozwolona jest jedna operacja na akapit — połącz kroki albo rozdziel je na dwa wywołania. Dokument się nie zmienił.`;
        if (!collisionErrors.some((e) => e.index === owner.step.index)) {
          collisionErrors.push({ index: owner.step.index, stepId: owner.step.stepId, reason });
        }
        if (!collisionErrors.some((e) => e.index === p.step.index)) {
          collisionErrors.push({ index: p.step.index, stepId: p.step.stepId, reason });
        }
      }
      if (collisionErrors.length > 0) {
        return { status: 'rejected', reason: collisionErrors[0]!.reason, stepErrors: collisionErrors };
      }
    }

    const preBytes = this.current;
    const preState = this.captureState();
    const author = steps[0]?.command.author ?? ASSISTANT;
    const folioSteps = prepared.filter((p): p is PreparedEdit | PreparedInsert | PreparedCommentNew => p.kind !== 'comment_reply');
    const replySteps = prepared.filter((p): p is PreparedCommentReply => p.kind === 'comment_reply');
    const insertSteps = prepared.filter((p): p is PreparedInsert => p.kind === 'insert');
    const opIdToStep = new Map(folioSteps.map((p) => [p.opId, p.step]));
    const hasNonComment = prepared.some((p) => p.step.tool !== 'propose_comment');
    const hasComment = prepared.some((p) => p.step.tool === 'propose_comment');
    const hasStyledInsert = insertSteps.some((p) => p.styleId !== undefined);
    const needsListParagraphStyle = insertSteps.some((p) => p.needsListParagraphStyle);
    const preparedBytes = needsListParagraphStyle ? await this.ensureListParagraphStyleBytes(this.current) : undefined;
    const parts = [
      ...(hasStyledInsert ? ['word/styles.xml'] : []),
      ...(hasComment ? COMMENT_PARTS : []),
    ];
    const touchedIds = [...new Set(prepared.flatMap((p) => p.touched))];

    const revisionsBefore = this.revisionSnapshot();
    const blocksBefore = new Set(this.folioBlocks().map((b) => b.id));
    const commentIdsBefore = new Set(this.folioComments().flatMap((c) => [c.id, ...c.replies.map((r) => r.id)]));

    const appliedByOpId = new Map<string, { revisionId?: number; revisionIds?: number[]; commentId?: number }>();
    const skippedStepErrors: Array<{ index: number; stepId: string; reason: string }> = [];
    const replyIdsByIndex = new Map<number, number>();
    let renumberMap: Map<number, number> | undefined;

    const defaultStyleId = insertSteps.length > 0 ? this.defaultParagraphStyleId() : 'Normal';
    const refused = await this.commit(author, (reviewer) => {
      if (folioSteps.length > 0) {
        const res = reviewer.applyDocumentOperations(
          this.batch(
            folioSteps.map((p) => p.folioOp),
            hasNonComment ? undefined : 'tracked-changes',
          ),
          this.applyOptions(reviewer),
        ) as {
          applied: Array<{ id: string; revisionId?: number; revisionIds?: number[]; commentId?: number }>;
          skipped: Array<{ id?: string; reason?: string }>;
        };
        if (res.skipped.length > 0 || res.applied.length !== folioSteps.length) {
          const culprits = res.skipped.filter((entry) => entry.reason !== 'atomicBatchRejected');
          const reported = culprits.length > 0 ? culprits : res.skipped;
          for (const entry of reported) {
            const matched = entry.id ? opIdToStep.get(entry.id) : undefined;
            const reason = FolioEngineSession.skippedReason(entry.reason);
            if (matched) {
              skippedStepErrors.push({ index: matched.index, stepId: matched.stepId, reason });
            }
          }
          return skippedStepErrors[0]?.reason ?? FolioEngineSession.skipped(res);
        }
        for (const item of res.applied) {
          appliedByOpId.set(item.id, item);
        }
      }
      for (const replyItem of replySteps) {
        const target = reviewer.getComments().find((c) => c.id === replyItem.parentId);
        const reply = target && reviewer.replyTo(target, {
          text: replyItem.step.command.body,
          author: replyItem.step.command.author,
          initials: replyItem.step.command.author.slice(0, 1),
        });
        if (!reply) {
          const reason = `nie zastosowano: silnik folio nie dodał odpowiedzi w wątku ${replyItem.step.command.replyToCommentId} (replyTo nie zwrócił odpowiedzi); dokument się nie zmienił.`;
          skippedStepErrors.push({ index: replyItem.step.index, stepId: replyItem.step.stepId, reason });
          return reason;
        }
        replyIdsByIndex.set(replyItem.step.index, reply.id);
      }
      return null;
    }, {
      parts,
      paragraphs: FolioEngineSession.touched(touchedIds),
      ...(hasNonComment ? this.proposalCheck() : {}),
      ...(insertSteps.length > 0
        ? {
            transform: (beforeXml: string, afterXml: string) => {
              const claimed = new Set<string>();
              let xml = afterXml;
              for (const ins of insertSteps) {
                xml = inheritRunFormatting(beforeXml, xml, ins.blockId, ins.step.command.text, defaultStyleId, claimed);
              }
              return xml;
            },
          }
        : {}),
      onRenumber: (map) => {
        renumberMap = map;
      },
    }, preparedBytes);

    if (refused) {
      if (refused.includes('pendingParagraphPropertyChange') && this.projection.mode === 'review' && insertSteps.length > 0) {
        return this.proposeBatchSequential(steps);
      }
      if (skippedStepErrors.length > 0) {
        return { status: 'rejected', reason: skippedStepErrors[0]!.reason, stepErrors: skippedStepErrors };
      }
      if (steps.length === 1) {
        return {
          status: 'rejected',
          reason: refused,
          stepErrors: [{ index: steps[0]!.index, stepId: steps[0]!.stepId, reason: refused }],
        };
      }
      if (allowBisect) {
        const culprit = await this.bisectBatchCommitFailure(steps);
        if (culprit) {
          return {
            status: 'rejected',
            reason: refused,
            stepErrors: [{ index: culprit.index, stepId: culprit.stepId, reason: culprit.reason }],
          };
        }
      }
      return { status: 'rejected', reason: refused };
    }

    // Attribution: map every step's created revisions / comments / paragraphs cleanly.
    const allChanges = this.folioChanges();
    const allAddedChangeIds = [...this.changeIds()].filter((id) => !revisionsBefore.has(id));
    const changeIdToRevIds = new Map(allAddedChangeIds.map((id) => [id, new Set(this.revisionIds(id))]));
    const blockToAnchor = new Map([...this.anchorBlocks].map(([anchor, blockId]) => [blockId, anchor]));
    const claimedNewBlockIds = new Set<string>();
    const draftEdits: OperationEdit[] = [];

    // Collect explicit revision w:ids per step from folio's applied response (mapped through any renumbering).
    const explicitRevIdsByIndex = new Map<number, Set<number>>();
    const allExplicitRevIds = new Set<number>();
    for (const p of prepared) {
      if (p.kind !== 'edit' && p.kind !== 'insert') continue;
      const applied = appliedByOpId.get(p.opId);
      const rawIds = applied?.revisionIds ?? (applied?.revisionId !== undefined ? [applied.revisionId] : []);
      const mapped = new Set(rawIds.map((id) => renumberMap?.get(id) ?? id));
      explicitRevIdsByIndex.set(p.step.index, mapped);
      for (const id of mapped) allExplicitRevIds.add(id);
    }

    const recordStepChangeMeta = (stepRevIds: ReadonlySet<number>, meta: ChangeMeta): string[] => {
      const stepAdded = allAddedChangeIds.filter((cid) => {
        const rids = changeIdToRevIds.get(cid);
        return rids ? [...rids].some((rid) => stepRevIds.has(rid)) : false;
      });
      const addedRevIds = new Set(stepAdded.flatMap((cid) => [...(changeIdToRevIds.get(cid) ?? [])]));
      const stepFolioOnly = [...stepRevIds]
        .filter((rid) => !addedRevIds.has(rid))
        .map((rid) => `chg_${rid}`);
      const proposalChangeIds = [...stepAdded, ...stepFolioOnly];
      const allStepRevIds = new Set([...addedRevIds, ...stepRevIds]);
      const proposalRevisions = allChanges
        .filter((change) => allStepRevIds.has(change.id))
        .map((change) => ({ kind: String(change.type), text: change.text }));
      const recorded: ChangeMeta = { ...meta, proposalChangeIds, proposalRevisions };
      for (const id of stepAdded) this.changeMeta.set(id, recorded);
      return stepAdded;
    };

    const stepResults: Array<BatchStepResult & { status: 'applied'; anchorId: string; afterAnchorId?: string }> = [];

    for (const p of prepared) {
      if (p.kind === 'edit') {
        const { command } = p.step;
        const stepRevIds = new Set(explicitRevIdsByIndex.get(p.step.index) ?? []);
        for (const c of allChanges) {
          if (revisionsBefore.has(`chg_${c.id}`)) continue;
          if (allExplicitRevIds.has(c.id) && !stepRevIds.has(c.id)) continue;
          if (c.blockId === p.blockId || (p.prevLastBlockId && c.blockId === p.prevLastBlockId && c.type === 'paragraphMarkDeleted')) {
            stepRevIds.add(c.id);
          }
        }
        const added = recordStepChangeMeta(stepRevIds, {
          reason: command.reason,
          legalBasis: command.legalBasis,
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        });
        const anchorId = blockToAnchor.get(p.blockId) ?? command.anchorId;
        const stableId = findParagraphByAnchor(this.projection.blocks, anchorId)?.paragraph.stableId ?? p.preStableId;
        if (this.projection.mode === 'draft') {
          const oneCharDelta = (command.newText.match(/[\t\n]/g) ?? []).length;
          draftEdits.push({
            anchorId: command.anchorId,
            afterAnchorId: anchorId,
            start: command.matchStart,
            end: command.matchEnd,
            delta: command.newText.length - oneCharDelta - (command.matchEnd - command.matchStart),
            oneCharDelta,
          });
        }
        stepResults.push({
          stepId: p.step.stepId,
          index: p.step.index,
          tool: 'propose_edit',
          status: 'applied',
          changeId: added[0],
          relatedChangeIds: added.slice(1),
          anchorId,
          ...(stableId ? { stableId } : {}),
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        });
      } else if (p.kind === 'insert') {
        const { command } = p.step;
        const stepRevIds = new Set(explicitRevIdsByIndex.get(p.step.index) ?? []);
        let createdBlockId = allChanges.find((c) => stepRevIds.has(c.id) && c.blockId !== null && !blocksBefore.has(c.blockId))?.blockId ?? undefined;
        if (!createdBlockId) {
          const blocksNow = this.folioBlocks();
          const candidate =
            blocksNow.find((b) => !blocksBefore.has(b.id) && !claimedNewBlockIds.has(b.id) && b.text === command.text)
            ?? blocksNow.find((b) => !blocksBefore.has(b.id) && !claimedNewBlockIds.has(b.id));
          createdBlockId = candidate?.id;
        }
        if (!createdBlockId || !blockToAnchor.has(createdBlockId)) {
          await this.restoreSnapshot(preBytes, preState);
          const reason = `nie zastosowano: silnik folio nie utworzył oczekiwanego nowego akapitu dla kroku „${p.step.stepId}” (sprawdzono bloki po zapisie); przywrócono stan sprzed partii. Dokument się nie zmienił.`;
          return {
            status: 'rejected',
            reason,
            stepErrors: [{ index: p.step.index, stepId: p.step.stepId, reason }],
          };
        }
        claimedNewBlockIds.add(createdBlockId);
        for (const c of allChanges) {
          if (revisionsBefore.has(`chg_${c.id}`)) continue;
          if (allExplicitRevIds.has(c.id) && !stepRevIds.has(c.id)) continue;
          if (c.blockId === createdBlockId) stepRevIds.add(c.id);
        }
        const added = recordStepChangeMeta(stepRevIds, {
          reason: command.reason,
          legalBasis: command.legalBasis,
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        });
        const anchorId = blockToAnchor.get(createdBlockId)!;
        const stableId = findParagraphByAnchor(this.projection.blocks, anchorId)?.paragraph.stableId;
        const afterAnchorId = p.afterTable ? command.afterAnchorId : (blockToAnchor.get(p.blockId) ?? command.afterAnchorId);
        if (this.projection.mode === 'draft') {
          draftEdits.push({ anchorId, afterAnchorId: anchorId, start: 0, end: 0, delta: 0, newParagraph: true });
        }
        stepResults.push({
          stepId: p.step.stepId,
          index: p.step.index,
          tool: 'propose_insert_paragraph',
          status: 'applied',
          changeId: added[0],
          relatedChangeIds: added.slice(1),
          anchorId,
          afterAnchorId,
          ...(stableId ? { stableId } : {}),
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        });
      } else if (p.kind === 'comment_new') {
        const { command } = p.step;
        const applied = appliedByOpId.get(p.opId);
        const commentNum = applied?.commentId
          ?? this.folioComments().find((c) => !commentIdsBefore.has(c.id) && c.blockId === p.blockId)?.id;
        const commentId = commentNum !== undefined ? `c_${commentNum}` : undefined;
        if (commentId) {
          this.commentMeta.set(commentId, {
            quote: command.quote,
            category: command.category,
            legalBasis: command.legalBasis,
            needsVerification: command.needsVerification,
            detectedCitations: command.detectedCitations,
            verifications: command.verifications,
          });
        }
        const anchorId = blockToAnchor.get(p.blockId) ?? command.anchorId;
        const stableId = findParagraphByAnchor(this.projection.blocks, anchorId)?.paragraph.stableId ?? p.preStableId;
        stepResults.push({
          stepId: p.step.stepId,
          index: p.step.index,
          tool: 'propose_comment',
          status: 'applied',
          commentId,
          anchorId,
          ...(stableId ? { stableId } : {}),
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        });
      } else {
        const { command } = p.step;
        const replyId = replyIdsByIndex.get(p.step.index);
        const threadId = this.projection.comments.find((t) => t.ooxmlId === String(p.parentId))?.id ?? `c_${p.parentId}`;
        const parentMeta = this.commentMeta.get(threadId);
        const commentMeta = {
          quote: command.quote,
          category: command.category,
          legalBasis: command.legalBasis,
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        };
        if (replyId !== undefined) {
          const replyMeta = {
            legalBasis: command.legalBasis,
            needsVerification: command.needsVerification,
            detectedCitations: command.detectedCitations,
            verifications: command.verifications,
          };
          this.commentMeta.set(`c_${replyId}`, { ...commentMeta, replies: undefined });
          if (parentMeta) parentMeta.replies = { ...(parentMeta.replies ?? {}), [`c_${replyId}`]: replyMeta };
        }
        const anchorId = (p.parentBlockId ? blockToAnchor.get(p.parentBlockId) : undefined) ?? command.anchorId;
        const stableId = findParagraphByAnchor(this.projection.blocks, anchorId)?.paragraph.stableId ?? p.preStableId;
        stepResults.push({
          stepId: p.step.stepId,
          index: p.step.index,
          tool: 'propose_comment',
          status: 'applied',
          commentId: replyId !== undefined ? `c_${replyId}` : undefined,
          anchorId,
          ...(stableId ? { stableId } : {}),
          needsVerification: command.needsVerification,
          detectedCitations: command.detectedCitations,
          verifications: command.verifications,
        });
      }
    }

    this.applyMetadata();
    this.projection.docRevision += 1;
    return {
      status: 'applied',
      docRevision: this.projection.docRevision,
      steps: stepResults,
      ...(draftEdits.length > 0 ? { draftEdits } : {}),
    };
  }

  /**
   * Rare fallback when a batch contains an insert after a styled tail paragraph (`pendingParagraphPropertyChange`):
   * runs each step sequentially on the session (re-mapping each step's pre-batch blockId to its shifted positional anchor),
   * bumps `docRevision` only once at the end, and rolls back completely if any step fails.
   */
  private async proposeBatchSequential(steps: readonly ValidatedBatchStep[]): Promise<BatchSessionOutcome> {
    const preBytes = this.current;
    const preState = this.captureState();
    const preBlockIdByIndex = new Map<number, string>();
    for (const step of steps) {
      if (step.tool === 'propose_edit') {
        const b = this.anchorBlocks.get(step.command.anchorId);
        if (b) preBlockIdByIndex.set(step.index, b);
      } else if (step.tool === 'propose_insert_paragraph' && !/^tbl_\d+$/.test(step.command.afterAnchorId)) {
        const b = this.anchorBlocks.get(step.command.afterAnchorId);
        if (b) preBlockIdByIndex.set(step.index, b);
      } else if (step.tool === 'propose_comment' && !step.command.replyToCommentId) {
        const b = this.anchorBlocks.get(step.command.anchorId);
        if (b) preBlockIdByIndex.set(step.index, b);
      }
    }
    const anchorOfBlock = (blockId: string | undefined, fallback: string) =>
      blockId ? ([...this.anchorBlocks].find(([, id]) => id === blockId)?.[0] ?? fallback) : fallback;

    const results: Array<BatchStepResult & { status: 'applied'; anchorId: string; afterAnchorId?: string }> = [];
    const draftEdits: OperationEdit[] = [];
    try {
      for (const step of steps) {
        const currentAnchor = anchorOfBlock(preBlockIdByIndex.get(step.index), step.tool === 'propose_insert_paragraph' ? step.command.afterAnchorId : step.command.anchorId);
        let res: ApplyResult;
        if (step.tool === 'propose_edit') {
          res = await this.proposeEdit({ ...step.command, anchorId: currentAnchor });
        } else if (step.tool === 'propose_insert_paragraph') {
          res = await this.proposeInsertParagraph({ ...step.command, afterAnchorId: currentAnchor });
        } else {
          res = await this.proposeComment(
            step.command.replyToCommentId ? step.command : { ...step.command, anchorId: currentAnchor },
          );
        }
        if (res.status !== 'applied') {
          await this.restoreSnapshot(preBytes, preState);
          const reason = res.reason ?? 'nie zastosowano: krok partii nie powiódł się; dokument się nie zmienił.';
          return { status: 'rejected', reason, stepErrors: [{ index: step.index, stepId: step.stepId, reason }] };
        }
        if (step.tool === 'propose_insert_paragraph') {
          if (!res.anchorId) {
            await this.restoreSnapshot(preBytes, preState);
            const reason = `nie zastosowano: silnik folio nie utworzył oczekiwanego nowego akapitu dla kroku „${step.stepId}” (sprawdzono bloki po zapisie); przywrócono stan sprzed partii. Dokument się nie zmienił.`;
            return { status: 'rejected', reason, stepErrors: [{ index: step.index, stepId: step.stepId, reason }] };
          }
          const createdBlock = this.anchorBlocks.get(res.anchorId);
          if (createdBlock) preBlockIdByIndex.set(step.index, createdBlock);
        }
        results.push({
          stepId: step.stepId,
          index: step.index,
          tool: step.tool,
          status: 'applied',
          ...(res.changeId !== undefined ? { changeId: res.changeId } : {}),
          ...(res.relatedChangeIds !== undefined ? { relatedChangeIds: res.relatedChangeIds } : {}),
          ...(res.commentId !== undefined ? { commentId: res.commentId } : {}),
          anchorId: res.anchorId ?? currentAnchor,
          ...(step.tool === 'propose_insert_paragraph' ? { afterAnchorId: currentAnchor } : {}),
          ...(res.stableId ? { stableId: res.stableId } : {}),
          needsVerification: step.command.needsVerification,
          detectedCitations: step.command.detectedCitations,
          verifications: step.command.verifications,
        });
      }
      // Refresh returned positional anchorIds in case later inserts shifted earlier steps' anchors.
      const blockToAnchor = new Map([...this.anchorBlocks].map(([anchor, blockId]) => [blockId, anchor]));
      for (const item of results) {
        const b = preBlockIdByIndex.get(item.index);
        if (b && blockToAnchor.has(b)) item.anchorId = blockToAnchor.get(b)!;
      }
      if (this.projection.mode === 'draft') {
        for (let i = 0; i < steps.length; i += 1) {
          const step = steps[i]!;
          const item = results[i]!;
          if (step.tool === 'propose_edit') {
            const oneCharDelta = (step.command.newText.match(/[\t\n]/g) ?? []).length;
            draftEdits.push({
              anchorId: step.command.anchorId,
              afterAnchorId: item.anchorId,
              start: step.command.matchStart,
              end: step.command.matchEnd,
              delta: step.command.newText.length - oneCharDelta - (step.command.matchEnd - step.command.matchStart),
              oneCharDelta,
            });
          } else if (step.tool === 'propose_insert_paragraph' && item.anchorId) {
            draftEdits.push({
              anchorId: item.anchorId,
              afterAnchorId: item.anchorId,
              start: 0,
              end: 0,
              delta: 0,
              newParagraph: true,
            });
          }
        }
      }
      this.projection.docRevision = preState.docRevision + 1;
      return {
        status: 'applied',
        docRevision: this.projection.docRevision,
        steps: results,
        ...(draftEdits.length > 0 ? { draftEdits } : {}),
      };
    } catch (error) {
      await this.restoreSnapshot(preBytes, preState);
      throw error;
    }
  }

  /**
   * Diagnostic bisection after a post-save guard refusal in `proposeBatch` to NAME the culprit step without
   * ever leaving a partial mutation behind.
   */
  private async bisectBatchCommitFailure(
    steps: readonly ValidatedBatchStep[],
  ): Promise<{ index: number; stepId: string; reason: string } | undefined> {
    const preBytes = this.current;
    const preState = this.captureState();
    const testSubset = async (subset: readonly ValidatedBatchStep[]): Promise<string | null> => {
      try {
        const outcome = await this.proposeBatchInternal(subset, false);
        return outcome.status === 'rejected' ? outcome.reason : null;
      } catch (error) {
        return error instanceof Error ? error.message : String(error);
      } finally {
        await this.restoreSnapshot(preBytes, preState);
      }
    };
    let current: readonly ValidatedBatchStep[] = steps;
    let lastReason: string | null = null;
    try {
      while (current.length > 1) {
        const mid = Math.floor(current.length / 2);
        const left = current.slice(0, mid);
        const leftErr = await testSubset(left);
        if (leftErr) {
          current = left;
          lastReason = leftErr;
          continue;
        }
        const right = current.slice(mid);
        const rightErr = await testSubset(right);
        if (rightErr) {
          current = right;
          lastReason = rightErr;
          continue;
        }
        return undefined;
      }
      if (current.length === 1 && lastReason) {
        return { index: current[0]!.index, stepId: current[0]!.stepId, reason: lastReason };
      }
      return undefined;
    } finally {
      await this.restoreSnapshot(preBytes, preState);
    }
  }

  /** w:ids behind one change of the projection (a replacement is a deletion and an insertion). */
  private revisionIds(changeId: string): number[] {
    const ids = new Set<number>();
    for (const para of paragraphsOf(this.projection)) {
      for (const seg of para.segments) {
        if (seg.changeId === changeId && seg.ooxmlId && /^\d+$/.test(seg.ooxmlId)) ids.add(Number(seg.ooxmlId));
      }
      if (para.trackedChangeId === changeId) {
        const id = /^chg_(\d+)$/.exec(changeId)?.[1];
        if (id) ids.add(Number(id));
      }
    }
    if (ids.size === 0) {
      // R2h: a paragraph mark's change is listed by its element (`part:word/document.xml:w:del:5`); its w:id is the number.
      // A change nested in another one is listed as `nested:<anchor>:w:del:<w:id>:<hash>`.
      const id = /^chg_(\d+)$/.exec(changeId)?.[1]
        ?? /^part:word\/document\.xml:w:(?:ins|del|moveFrom|moveTo):(\d+)$/.exec(changeId)?.[1]
        ?? /^nested:[^:]+:w:(?:ins|del|moveFrom|moveTo):(\d+):/.exec(changeId)?.[1];
      if (id) ids.add(Number(id));
    }
    return [...ids];
  }

  /**
   * The changes one proposal made, as recorded when it was made (`proposalChangeIds`), limited to the ones still in
   * the document. A change without that record (foreign, or from an older case file) stands alone.
   */
  private operationGroup(changeId: string, live?: ReadonlySet<string>): string[] {
    const recorded = this.changeMeta.get(changeId)?.proposalChangeIds;
    if (!recorded) return [changeId];
    const snapshot = live ?? this.revisionSnapshot();
    return [changeId, ...recorded.filter((id) => id !== changeId && snapshot.has(id))];
  }

  private buildPlanContext(): {
    known: Map<number, FolioReviewChange>;
    blockOrder: string[];
    blockIndex: Map<string, number>;
    paraByBlockId: Map<string, ParagraphBlock>;
    revisionIdsByChangeId: Map<string, number[]>;
    liveSnapshot: Set<string>;
  } {
    const changes = this.folioChanges();
    const known = new Map(changes.map((change) => [change.id, change]));
    const blockOrder = this.folioBlocks().map((block) => block.id);
    const blockIndex = new Map(blockOrder.map((id, idx) => [id, idx]));
    const paraByBlockId = new Map<string, ParagraphBlock>();
    const idSets = new Map<string, Set<number>>();
    const liveSnapshot = new Set<string>(changes.map((change) => `chg_${change.id}`));
    for (const para of paragraphsOf(this.projection)) {
      const blockId = this.anchorBlocks.get(para.anchorId);
      if (blockId && !paraByBlockId.has(blockId)) paraByBlockId.set(blockId, para);
      for (const seg of para.segments) {
        if (seg.type === 'text' || !seg.changeId) continue;
        liveSnapshot.add(seg.changeId);
        if (seg.ooxmlId && /^\d+$/.test(seg.ooxmlId)) {
          let set = idSets.get(seg.changeId);
          if (!set) {
            set = new Set();
            idSets.set(seg.changeId, set);
          }
          set.add(Number(seg.ooxmlId));
        }
      }
      if (para.trackedChangeId) {
        liveSnapshot.add(para.trackedChangeId);
        const id = /^chg_(\d+)$/.exec(para.trackedChangeId)?.[1];
        if (id) {
          let set = idSets.get(para.trackedChangeId);
          if (!set) {
            set = new Set();
            idSets.set(para.trackedChangeId, set);
          }
          set.add(Number(id));
        }
      }
    }
    const revisionIdsByChangeId = new Map<string, number[]>();
    for (const [k, v] of idSets) revisionIdsByChangeId.set(k, [...v]);
    return { known, blockOrder, blockIndex, paraByBlockId, revisionIdsByChangeId, liveSnapshot };
  }

  private revisionIdsInContext(changeId: string, ctx?: ReturnType<FolioEngineSession['buildPlanContext']>): number[] {
    if (!ctx) return this.revisionIds(changeId);
    const direct = ctx.revisionIdsByChangeId.get(changeId);
    if (direct && direct.length > 0) return direct;
    const id = /^chg_(\d+)$/.exec(changeId)?.[1]
      ?? /^part:word\/document\.xml:w:(?:ins|del|moveFrom|moveTo):(\d+)$/.exec(changeId)?.[1]
      ?? /^nested:[^:]+:w:(?:ins|del|moveFrom|moveTo):(\d+):/.exec(changeId)?.[1];
    return id ? [Number(id)] : [];
  }

  /**
   * R-WC6: when Word or WordCraft places a comment/bookmark marker inside a tracked insertion or deletion, OOXML
   * splits it into adjacent `<w:ins>` / `<w:del>` elements with distinct `w:id`s, while folio coalesces them into a
   * single `FolioReviewChange` under the first `w:id`. In a bulk decision where every coalesced `w:id` is explicitly
   * authorized (`allowedIds`), collect those contiguous unlisted `w:id`s when their joined text matches `change.text`.
   */
  private coalescedRevisions(
    change: FolioReviewChange,
    known: ReadonlyMap<number, FolioReviewChange>,
    allowedIds: ReadonlySet<number>,
    /** A single decision: also the revisions of the same author that hold no text at all (only a comment reference or marker). */
    textless = false,
    paraByBlockId?: ReadonlyMap<string, ParagraphBlock>,
  ): { ids: number[]; changeIds: string[] } {
    const segKind = /insert|moveTo/i.test(String(change.type)) ? 'ins' : /delet|moveFrom/i.test(String(change.type)) ? 'del' : undefined;
    if (!segKind || !change.blockId || typeof change.text !== 'string') return { ids: [], changeIds: [] };
    const para = paraByBlockId
      ? paraByBlockId.get(change.blockId)
      : paragraphsOf(this.projection).find((p) => this.anchorBlocks.get(p.anchorId) === change.blockId);
    if (!para) return { ids: [], changeIds: [] };
    const anchorIdx = para.segments.findIndex((seg) => seg.type === segKind && seg.ooxmlId === String(change.id));
    if (anchorIdx < 0) return { ids: [], changeIds: [] };
    const isInlineMarker = (seg: TextSegment) => seg.type === 'text' && seg.text === '' && Boolean(seg.rawInlineXml);
    const isCoalescable = (seg: TextSegment) =>
      seg.type === segKind
      && seg.author === change.author
      && Boolean(seg.ooxmlId && /^\d+$/.test(seg.ooxmlId))
      && (Number(seg.ooxmlId) === change.id
        || (!known.has(Number(seg.ooxmlId)) && allowedIds.has(Number(seg.ooxmlId)))
        // A textless one goes with it even when folio lists it on its own: folio's single decision takes it along anyway.
        || (textless && seg.text === ''));
    let lo = anchorIdx;
    for (let i = anchorIdx - 1; i >= 0; i -= 1) {
      const seg = para.segments[i]!;
      if (isInlineMarker(seg)) continue;
      if (isCoalescable(seg)) lo = i;
      else break;
    }
    let hi = anchorIdx;
    for (let i = anchorIdx + 1; i < para.segments.length; i += 1) {
      const seg = para.segments[i]!;
      if (isInlineMarker(seg)) continue;
      if (isCoalescable(seg)) hi = i;
      else break;
    }
    const matched = para.segments.slice(lo, hi + 1).filter(isCoalescable);
    if (matched.map((seg) => seg.text).join('') !== change.text) return { ids: [], changeIds: [] };
    const ids = [...new Set(matched.map((seg) => Number(seg.ooxmlId!)).filter((id) => id !== change.id))];
    const changeIds = [...new Set(matched.map((seg) => seg.changeId).filter((id): id is string => Boolean(id)))];
    return { ids, changeIds };
  }

  /**
   * What deciding one listed change means: its proposal's group, the XML w:ids behind it, the ones folio lists, and the
   * paragraphs the decision may touch. A sentence when it cannot be decided here.
   */
  private planDecision(
    changeId: string,
    allowedCoalescedIds?: ReadonlySet<number>,
    ctx?: ReturnType<FolioEngineSession['buildPlanContext']>,
  ): DecisionPlan | string {
    const group = [...this.operationGroup(changeId, ctx?.liveSnapshot)];
    const ids = [...new Set(group.flatMap((id) => this.revisionIdsInContext(id, ctx)))];
    const known = ctx?.known ?? new Map(this.folioChanges().map((change) => [change.id, change]));
    const targets = ids.filter((id) => known.has(id));
    if (targets.length === 0 && changeId.startsWith('part:')) {
      return `nie zastosowano: zmiany ${changeId} poza treścią główną nie można rozstrzygnąć pojedynczo w TropWord — rozstrzygnij ją w zewnętrznym edytorze (np. Word lub WordCraft); decyzji nie zapisano.`;
    }
    if (targets.length === 0) {
      return `nie zastosowano: zmiany ${changeId} nie ma na liście zmian, które silnik folio rozstrzyga pojedynczo (sprawdzono w:id ${ids.join(', ')} w getChanges()); decyzji nie zapisano.`;
    }
    // R2f (item 1): never resolve a revision that is not one the proposal recorded (kind and text).
    const recordedRevisions = this.changeMeta.get(changeId)?.proposalRevisions;
    if (recordedRevisions) {
      const left = recordedRevisions.map((revision) => `${revision.kind}\0${revision.text}`);
      for (const id of targets) {
        const change = known.get(id)!;
        const index = left.indexOf(`${change.type}\0${change.text}`);
        if (index < 0) {
          return `nie zastosowano: w:id ${id} należy teraz do innej rewizji (${change.type} „${change.text}”) niż te, które zapisano przy propozycji ${changeId} (sprawdzono rodzaj i tekst każdej rewizji z zapisem propozycji); decyzji nie zapisano.`;
        }
        left.splice(index, 1);
      }
    }
    // A comment Word anchors in a tracked insertion is written as separate insertions of the same author around its
    // markers; folio decides them with the neighbour that holds the text. Such an insertion that holds no text (only the
    // comment reference) goes with it also in a single decision: it changes no text, and the guard is told it was decided.
    for (const id of targets) {
      const coalesced = this.coalescedRevisions(known.get(id)!, known, allowedCoalescedIds ?? new Set(), true, ctx?.paraByBlockId);
      for (const extraId of coalesced.ids) if (!ids.includes(extraId)) ids.push(extraId);
      for (const extraChangeId of coalesced.changeIds) if (!group.includes(extraChangeId)) group.push(extraChangeId);
    }
    const blocks = [...new Set(targets.map((id) => known.get(id)!.blockId).filter((id): id is string => Boolean(id)))];
    // R2h (finding 1): deciding a paragraph mark joins its paragraph with the next one, so that one is in scope too.
    const order = ctx?.blockOrder ?? this.folioBlocks().map((block) => block.id);
    for (const id of targets) {
      const change = known.get(id)!;
      if (!/^paragraphMark/.test(String(change.type)) || !change.blockId) continue;
      const idx = ctx ? (ctx.blockIndex.get(change.blockId) ?? -1) : order.indexOf(change.blockId);
      const next = idx >= 0 ? order[idx + 1] : undefined;
      if (next) blocks.push(next);
    }
    return { changeId, group, ids, targets, blocks };
  }

  /**
   * Decides the planned changes in ONE folio step: one save, one scope guard over all their paragraphs, one
   * post-condition that the document is the one before with exactly all their w:ids decided (R5b: a bulk decision is
   * one step instead of one per change; deciding a set at once and one by one give the same document).
   */
  private async commitDecisions(
    plans: readonly DecisionPlan[],
    action: 'accept' | 'reject',
    isolateReviewer = false,
  ): Promise<string | null> {
    return this.commitDecisionsOnce(plans, action, isolateReviewer);
  }

  private commitDecisionsOnce(
    plans: readonly DecisionPlan[],
    action: 'accept' | 'reject',
    isolateReviewer = false,
  ): Promise<string | null> {
    const ids = [...new Set(plans.flatMap((plan) => plan.ids))];
    const label = plans.map((plan) => plan.changeId).join(', ');
    return this.commit(ASSISTANT, (reviewer) => {
      const all = plans.flatMap((plan) => plan.targets);
      // A single decision goes through folio's public acceptChange / rejectChange; a bulk one is resolved together.
      const successors = plans.length > 1 ? resolveTogether(reviewer, all, action) : undefined;
      if (typeof successors === 'string') return successors;
      for (const plan of plans) {
        for (const target of plan.targets) {
          const successor = successors?.get(target);
          if (successor === null) continue;
          const id = successor ?? target;
          const ok = action === 'accept' ? reviewer.acceptChange(id) : reviewer.rejectChange(id);
          if (!ok && reviewer.getChanges().some((change) => change.id === id)) {
            return `nie zastosowano: silnik folio nie ${action === 'accept' ? 'przyjął' : 'odrzucił'} zmiany ${plan.changeId} (w:id ${id} nadal jest na liście getChanges()); decyzji nie zapisano.`;
          }
        }
      }
      return null;
    }, {
      parts: [],
      paragraphs: FolioEngineSession.touched([...new Set(plans.flatMap((plan) => plan.blocks))]),
      preserves: action === 'accept' ? 'A' : 'R',
      decided: new Set(ids),
      decisionAction: action,
      post: (beforeXml, afterXml) => {
        const mismatch = decisionMismatch(beforeXml, afterXml, new Set(ids), action); // the group's XML ids: folio may list one change for several w:del
        if (!mismatch) return null;
        const what = mismatch === 'R' ? 'tekst oryginalny (bez nierozstrzygniętych wstawień, z tekstem usuniętym)'
          : mismatch === 'A' ? 'tekst po przyjęciu wszystkich zmian'
          : 'zbiór pozostałych nierozstrzygniętych zmian (rodzaj, autor, tekst, miejsce)';
        return `nie zastosowano: po ${action === 'accept' ? 'przyjęciu' : 'odrzuceniu'} ${plans.length === 1 ? 'zmiany' : 'zmian'} ${label} ${what} nie zgadzałby się z dokumentem sprzed decyzji, w którym rozstrzygnięto dokładnie w:id ${ids.join(', ')} (oba odczytano własnym parserem z word/document.xml); przywrócono stan sprzed decyzji i decyzji nie zapisano.`;
      },
    }, undefined, isolateReviewer);
  }

  /**
   * Resolves a tracked change inside a header, footer, footnote, or endnote part directly in OOXML,
   * patching ONLY that story part in the ZIP package while leaving word/document.xml and every other
   * part byte-identical, then verifying scope and reloading the Folio reviewer.
   */
  private async decideStoryPart(
    changeId: string,
    action: 'accept' | 'reject',
    lawyerAuthor: string,
  ): Promise<ApplyResult> {
    const scratch = await parseDocxBuffer(this.current, {
      ...this.meta,
      docRevision: this.projection.docRevision,
      mode: this.projection.mode,
      lastCheckpointAt: this.projection.lastCheckpointAt,
    });
    const resolved = resolveStoryChange(scratch, changeId, action, lawyerAuthor);
    if (!resolved) {
      return refusal(`nie zastosowano: nie znaleziono zmiany ${changeId} w nagłówku, stopce lub przypisie; decyzji nie zapisano.`);
    }
    if (resolved.status !== 'applied') {
      return refusal(resolved.reason ?? 'nie zastosowano: tej zmiany w nagłówku, stopce lub przypisie nie można rozstrzygnąć pojedynczo; decyzji nie zapisano.');
    }
    const dirtyParts: Array<[string, string]> = [];
    for (const [file, part] of storyPartsByDocument.get(scratch) ?? []) {
      if (!part.dirty) continue;
      if (!storyPartName.test(file)) {
        return refusal(`nie zastosowano: rozstrzygnięcie zmiany ${changeId} zmieniłoby nieoczekiwaną część pakietu (${file}); decyzji nie zapisano.`);
      }
      dirtyParts.push([file, declaredAsUtf8(repairParagraphContainers(part.xml))]);
    }
    if (dirtyParts.length === 0) {
      return refusal(`nie zastosowano: rozstrzygnięcie zmiany ${changeId} nie zmieniło treści nagłówka, stopki ani przypisu; decyzji nie zapisano.`);
    }
    const zip = await JSZip.loadAsync(this.current);
    for (const [file, xml] of dirtyParts) {
      const existing = zip.file(file);
      zip.file(file, xml, existing ? { date: existing.date, createFolders: false } : { createFolders: false });
    }
    const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const violation = await describeScopeViolation(this.current, nextBytes, {
      parts: dirtyParts.map(([file]) => file),
      paragraphs: new Set(),
      repack: false,
    });
    if (violation) return refusal(violation);

    const nextReviewer = await this.openReviewer(nextBytes, ASSISTANT);
    if (nextReviewer.snapshot().blocks.length === 0 && this.folioBlocks().length > 0) {
      return refusal('nie zastosowano: po rozstrzygnięciu zmiany w nagłówku, stopce lub przypisie treść główna dokumentu okazała się pusta; decyzji nie zapisano.');
    }
    this.reviewer = nextReviewer;
    this.current = nextBytes;
    this.pending = false;
    await this.rebuild(nextBytes);
    this.changeMeta.delete(changeId);
    for (const rel of resolved.relatedChangeIds ?? []) this.changeMeta.delete(rel);
    this.projection.docRevision += 1;
    return {
      status: 'applied',
      changeId,
      ...(resolved.relatedChangeIds?.length ? { relatedChangeIds: resolved.relatedChangeIds } : {}),
      docRevision: this.projection.docRevision,
    };
  }

  /**
   * Rejects one or more tracked paragraph-mark insertions (`<w:pPr><w:rPr><w:ins w:id="..."/></w:rPr></w:pPr>`)
   * across block-level `<w:sdt>` boundaries (such as Google Docs redline exports) directly on `word/document.xml`,
   * because folio's `rejectChange` strips the mark without merging across `<w:sdt>` boundaries. Keeps every other
   * part and every other author's revision/comment byte-for-byte, verified in one step by `decisionMismatch`,
   * `describeScopeViolation`, and a fresh `FolioDocxReviewer` reload. Returns `undefined` when no plan crosses a
   * block `<w:sdt>` boundary (or can be merged safely), letting the caller fall through to the standard folio path.
   */
  private async tryRejectBlockSdtParagraphMarks(
    plans: readonly DecisionPlan[],
  ): Promise<{ appliedPlans: DecisionPlan[]; refusal?: string } | undefined> {
    if (plans.length === 0 || !this.documentXml.includes('<w:sdt')) return undefined;
    const known = new Map(this.folioChanges().map((change) => [change.id, change]));
    const beforeXml = await documentXml(this.current);
    let workingXml = beforeXml;
    const appliedPlans: DecisionPlan[] = [];
    const appliedIds = new Set<number>();
    const scopeParagraphs = new Set<string>();
    let totalDroppedSdts = 0;

    for (const plan of plans) {
      if (plan.targets.length !== 1 || plan.ids.length !== 1) continue;
      const targetId = plan.targets[0]!;
      const targetChange = known.get(targetId);
      if (!targetChange || targetChange.type !== 'paragraphMarkInserted') continue;
      const patched = rejectBlockSdtInsertedMarkXml(workingXml, targetId);
      if (!patched) continue;
      workingXml = patched.xml;
      appliedPlans.push(plan);
      appliedIds.add(targetId);
      for (const block of plan.blocks) scopeParagraphs.add(block);
      if (patched.removedParaId) scopeParagraphs.add(patched.removedParaId);
      if (patched.targetParaId) scopeParagraphs.add(patched.targetParaId);
      totalDroppedSdts += patched.droppedSdtCount;
    }
    if (appliedPlans.length === 0) return undefined;

    const label = appliedPlans.map((plan) => plan.changeId).join(', ');
    const idList = [...appliedIds].join(', ');
    const mismatch = decisionMismatch(beforeXml, workingXml, appliedIds, 'reject');
    if (mismatch) {
      const what = mismatch === 'R' ? 'tekst oryginalny (bez nierozstrzygniętych wstawień, z tekstem usuniętym)'
        : mismatch === 'A' ? 'tekst po przyjęciu wszystkich zmian'
        : 'zbiór pozostałych nierozstrzygniętych zmian (rodzaj, autor, tekst, miejsce)';
      return {
        appliedPlans: [],
        refusal: `nie zastosowano: po odrzuceniu ${appliedPlans.length === 1 ? 'zmiany' : 'zmian'} ${label} ${what} nie zgadzałby się z dokumentem sprzed decyzji, w którym rozstrzygnięto dokładnie w:id ${idList} (oba odczytano własnym parserem z word/document.xml); przywrócono stan sprzed decyzji i decyzji nie zapisano.`,
      };
    }

    const zip = await JSZip.loadAsync(this.current);
    const existing = zip.file('word/document.xml');
    zip.file(
      'word/document.xml',
      declaredAsUtf8(workingXml),
      existing ? { date: existing.date, createFolders: false } : { createFolders: false },
    );
    const nextBytes = await fromFolioView(
      await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
      this.utf16,
    );

    const violation = await describeScopeViolation(this.current, nextBytes, {
      parts: ['word/document.xml'],
      paragraphs: scopeParagraphs,
      repack: false,
      allowDropEmptiedSdts: totalDroppedSdts > 0,
    });
    if (violation) return { appliedPlans: [], refusal: violation };

    const nextReviewer = await this.openReviewer(nextBytes, ASSISTANT);
    if (nextReviewer.snapshot().blocks.length === 0 && this.folioBlocks().length > 0) {
      return {
        appliedPlans: [],
        refusal: 'nie zastosowano: po odrzuceniu znaku podziału akapitu treść główna dokumentu okazała się pusta; decyzji nie zapisano.',
      };
    }
    const remainingIds = new Set(nextReviewer.getChanges().map((change) => change.id));
    for (const id of appliedIds) {
      if (remainingIds.has(id)) {
        return {
          appliedPlans: [],
          refusal: `nie zastosowano: po odrzuceniu ${appliedPlans.length === 1 ? 'zmiany' : 'zmian'} ${label} (w:id ${id}) nadal jest na liście getChanges(); decyzji nie zapisano.`,
        };
      }
    }

    this.reviewer = nextReviewer;
    this.readCache = undefined;
    this.current = nextBytes;
    this.pending = false;
    this.lastSaveRepacked = false;
    for (const revision of FolioEngineSession.revisions(this.folioChanges())) this.revisionIdsSeen.add(revision.id);
    await this.rebuild(nextBytes, undefined, workingXml);
    for (const plan of appliedPlans) {
      for (const id of plan.group) this.changeMeta.delete(id);
      this.projection.docRevision += 1;
    }
    return { appliedPlans };
  }

  private async decide(
    changeId: string,
    action: 'accept' | 'reject',
    lawyerAuthor: string,
    allowedCoalescedIds?: ReadonlySet<number>,
    isolateReviewer = false,
  ): Promise<ApplyResult> {
    if (STORY_PART_CHANGE_ID.test(changeId)) {
      return this.decideStoryPart(changeId, action, lawyerAuthor);
    }
    void lawyerAuthor;
    const plan = this.planDecision(changeId, allowedCoalescedIds);
    if (typeof plan === 'string') return refusal(plan);
    if (action === 'reject') {
      const direct = await this.tryRejectBlockSdtParagraphMarks([plan]);
      if (direct !== undefined) {
        if (direct.refusal) return refusal(direct.refusal);
        return { status: 'applied', changeId, relatedChangeIds: plan.group.slice(1), docRevision: this.projection.docRevision };
      }
    }
    const refused = await this.commitDecisions([plan], action, isolateReviewer);
    if (refused) return refusal(refused);
    for (const id of plan.group) this.changeMeta.delete(id);
    this.projection.docRevision += 1;
    return { status: 'applied', changeId, relatedChangeIds: plan.group.slice(1), docRevision: this.projection.docRevision };
  }

  acceptChange(changeId: string, lawyerAuthor: string): Promise<ApplyResult> {
    return this.decide(changeId, 'accept', lawyerAuthor);
  }

  rejectChange(changeId: string, lawyerAuthor: string): Promise<ApplyResult> {
    return this.decide(changeId, 'reject', lawyerAuthor);
  }

  async resolveChangesByAuthor(
    action: 'accept' | 'reject',
    onlyAuthor: string | undefined,
    listedChanges: readonly TrackedChangeSummary[],
    lawyerAuthor: string,
  ): Promise<ResolveByAuthorOutcome> {
    const targets = onlyAuthor ? listedChanges.filter((change) => change.author === onlyAuthor) : listedChanges;
    const flaggedChangeIds = action === 'accept'
      ? [...new Set(targets.filter((change) => change.needsVerification).map(({ changeId }) => changeId))]
      : [];
    if (flaggedChangeIds.length > 0) return { targets, changeIds: [], flaggedChangeIds };
    // R2h (finding 4): a listed change counts as resolved when every w:id behind it left folio's list of changes, so
    // one listed under two names (chg_1 in a proposal's group, part:…:w:ins:1 in the list) is counted once and right.
    const initialCtx = this.buildPlanContext();
    const idsOf = new Map(targets.map(({ changeId }) => [changeId, this.revisionIdsInContext(changeId, initialCtx)]));
    const allowedTargetIds = new Set(targets.flatMap(({ changeId }) => idsOf.get(changeId)!));
    const open = () => new Set(this.folioChanges().map((change) => change.id));
    // R5b-H: the revisions open before this bulk decision, by w:id (kind and author kept to attribute survivors).
    const openBefore = new Map(this.folioChanges().map((change) => [change.id, change]));
    const resolvedGroupIds = new Set<string>();
    const buildPlans = (
      candidateChangeIds: readonly string[],
      ctx = this.buildPlanContext(),
    ): DecisionPlan[] => {
      const plans: DecisionPlan[] = [];
      const planned = new Set<number>();
      for (const changeId of candidateChangeIds) {
        if (!idsOf.get(changeId)!.some((id) => ctx.known.has(id))) continue;
        const plan = this.planDecision(changeId, allowedTargetIds, ctx);
        if (typeof plan === 'string' || plan.targets.some((id) => planned.has(id))) continue;
        for (const id of plan.targets) planned.add(id);
        plans.push(plan);
      }
      return plans;
    };
    const markResolved = (plans: readonly DecisionPlan[]) => {
      for (const plan of plans) {
        for (const id of plan.group) {
          this.changeMeta.delete(id);
          resolvedGroupIds.add(id);
        }
        this.projection.docRevision += 1;
      }
    };
    // R5b + bulk perf: resolve all eligible changes in one folio batch (or a few large batches via type-split /
    // bisection) so a single unsafe change (e.g. comment-whole-range or a paragraph mark next to a table/SDT) does
    // not force an O(N) one-by-one fallback over hundreds of safe changes. Every batch runs through the exact same
    // guards (scope guard, decisionMismatch, stableRevisionBytes). Small failed batches (<= BISECT_THRESHOLD) drop
    // directly to the one-by-one loop below.
    const BISECT_THRESHOLD = 4;
    const resolveBatch = async (
      candidateChangeIds: readonly string[],
      allowTypeSplit: boolean,
      preplanned?: DecisionPlan[],
      isolateReviewer = false,
    ): Promise<void> => {
      const plans = preplanned ?? buildPlans(candidateChangeIds);
      const batchable = plans.length > 1 || plans.some((plan) => plan.ids.length > plan.targets.length);
      if (!batchable) return;
      const refused = await this.commitDecisions(plans, action, isolateReviewer);
      if (!refused) {
        markResolved(plans);
        return;
      }
      if (allowTypeSplit && plans.length > BISECT_THRESHOLD) {
        const kinds = new Map(this.folioChanges().map((change) => [change.id, String(change.type)]));
        const isParaMarkPlan = (plan: DecisionPlan) =>
          plan.targets.some((id) => /^paragraphMark/.test(kinds.get(id) ?? ''));
        const inlineIds = plans.filter((plan) => !isParaMarkPlan(plan)).map((plan) => plan.changeId);
        const paraMarkIds = plans.filter(isParaMarkPlan).map((plan) => plan.changeId);
        if (inlineIds.length > 0 && paraMarkIds.length > 0) {
          await resolveBatch(inlineIds, false, undefined, true);
          await resolveBatch(paraMarkIds, false, undefined, true);
          return;
        }
      }
      if (plans.length > BISECT_THRESHOLD) {
        const mid = Math.ceil(plans.length / 2);
        await resolveBatch(plans.slice(0, mid).map((plan) => plan.changeId), false, undefined, true);
        await resolveBatch(plans.slice(mid).map((plan) => plan.changeId), false, undefined, true);
      }
    };
    const initialPlans = buildPlans(targets.map(({ changeId }) => changeId), initialCtx);
    const initialIdSet = new Set(initialPlans.flatMap((plan) => plan.ids));
    const deferredSdtMarkIds = action === 'reject'
      ? blockSdtInsertedMarkIds(this.documentXml, initialIdSet)
      : new Set<number>();
    const primaryPlans = deferredSdtMarkIds.size > 0
      ? initialPlans.filter((plan) => !plan.ids.some((id) => deferredSdtMarkIds.has(id)))
      : initialPlans;
    await resolveBatch(primaryPlans.map((plan) => plan.changeId), true, primaryPlans);
    if (deferredSdtMarkIds.size > 0) {
      const sdtChangeIds = initialPlans
        .filter((plan) => plan.ids.some((id) => deferredSdtMarkIds.has(id)))
        .map((plan) => plan.changeId);
      const sdtPlans = buildPlans(sdtChangeIds);
      const direct = await this.tryRejectBlockSdtParagraphMarks(sdtPlans);
      if (direct && !direct.refusal) {
        for (const plan of direct.appliedPlans) {
          for (const id of plan.group) resolvedGroupIds.add(id);
        }
      }
    }
    // R2h (finding 2): a change nested in another one may be decidable only after the outer one; passes repeat while
    // one of them resolves something. Any deferred risk plan or small refused sub-batch is decided here one by one
    // using an isolated forked reviewer so refusals never have to re-parse the whole package from bytes.
    for (let progress = true; progress;) {
      progress = false;
      let live = open();
      for (const { changeId } of targets) {
        if (!idsOf.get(changeId)!.some((id) => live.has(id))) continue;
        const result = await this.decide(changeId, action, lawyerAuthor, allowedTargetIds, true);
        if (result.status === 'applied') {
          progress = true;
          resolvedGroupIds.add(changeId);
          for (const rel of result.relatedChangeIds ?? []) resolvedGroupIds.add(rel);
          live = open();
        }
      }
    }
    const left = open();
    const leftProjection = this.changeIds();
    const remainingXmlIds = revisionTagIds(await documentXml(this.current));
    // R5b-H: a revision open now that was not open before is one that survived under a new w:id (folio renumbers, e.g.
    // after a paragraph join). A target whose old w:ids left the list counts as resolved only when no survivor can be
    // it: a survivor of the same kind and author as one of its revisions could be. Under-reporting is safe, a change
    // reported as decided that is still in the file is not.
    const kindOf = (type: unknown) => (/insert|moveTo/i.test(String(type)) ? 'ins' : /delet|moveFrom/i.test(String(type)) ? 'del' : String(type));
    const survivors = this.folioChanges().filter((change) => !openBefore.has(change.id));
    const couldBe = (ids: readonly number[]) => survivors.some((survivor) => ids.some((id) => {
      const was = openBefore.get(id);
      return was !== undefined && kindOf(was.type) === kindOf(survivor.type) && was.author === survivor.author;
    }));
    const bodyChangeIds = targets
      .filter(({ changeId }) => {
        if (STORY_PART_CHANGE_ID.test(changeId)) return false;
        const targetIds = idsOf.get(changeId)!;
        if (targetIds.length === 0) return false;
        if (leftProjection.has(changeId)) return false;
        if (!targetIds.every((id) => !left.has(id) && !remainingXmlIds.has(id))) return false;
        // R-WC6: a revision folio never listed separately (e.g. coalesced into an adjacent mark) must only
        // count as resolved when an applied decision actually resolved it, never merely by absence from `left`.
        if (!targetIds.some((id) => openBefore.has(id)) && !resolvedGroupIds.has(changeId)) return false;
        return !couldBe(targetIds);
      })
      .map(({ changeId }) => changeId);

    // Resolve eligible story-part targets (headers, footers, footnotes, endnotes) cleanly after body decisions.
    const storyTargets = targets.filter(({ changeId }) => STORY_PART_CHANGE_ID.test(changeId));
    const resolvedStoryIds = new Set<string>();
    for (const { changeId } of storyTargets) {
      if (resolvedStoryIds.has(changeId)) continue;
      const result = await this.decideStoryPart(changeId, action, lawyerAuthor);
      if (result.status === 'applied') {
        resolvedStoryIds.add(changeId);
        for (const rel of result.relatedChangeIds ?? []) resolvedStoryIds.add(rel);
      }
    }
    const leftAfterStory = storyTargets.length > 0 ? this.changeIds() : leftProjection;
    const storyChangeIds = storyTargets
      .filter(({ changeId }) => resolvedStoryIds.has(changeId) && !leftAfterStory.has(changeId))
      .map(({ changeId }) => changeId);

    const changeIds = [...bodyChangeIds, ...storyChangeIds];
    return { targets, changeIds, flaggedChangeIds };
  }

  /**
   * R5b-1: the same rules and the same segments as the old engine (`typographyUpdates`). In draft mode the plain text is
   * rewritten directly (small replacements, no tracking), in one step. An insertion of the assistant is rewritten as a
   * tracked change of the assistant: folio removes the old insertion and inserts its new text, one step per insertion,
   * and a post-condition read from the saved bytes checks that nothing else changed. The proposal's record (reason, the
   * set a decision resolves) moves to the new insertion. A refusal returns to the bytes before the whole typography.
   */
  async applyTypography(scope: TypographyScope): Promise<TypographyApplyResult> {
    const model = this.projection;
    const done = (status: 'applied' | 'rejected', updatedSegments: number, reason?: string): TypographyApplyResult =>
      ({ status, ...(reason ? { reason } : {}), updatedSegments, docRevision: model.docRevision });
    if (scope === 'full_clean_no_track_changes' && model.mode === 'review') return done('rejected', 0, TYPOGRAPHY_REVIEW_LOCK);
    const initial = typographyUpdates(model, scope);
    const blocker = initial.find(({ para }) => para.paragraphRewriteBlocker)?.para.paragraphRewriteBlocker;
    if (blocker) return done('rejected', 0, blocker);
    if (initial.length === 0) return done('applied', 0);
    const start = this.current;
    const startMeta = new Map(this.changeMeta);
    const refuse = async (reason: string) => {
      if (this.current !== start) await this.restore(start);
      this.changeMeta = startMeta;
      this.applyMetadata();
      return done('rejected', 0, reason);
    };
    const plain = initial.filter(({ segment }) => segment.type === 'text');
    if (plain.length > 0) {
      const refused = await this.typographyPlain(plain);
      if (refused) return refuse(refused);
    }
    for (let step = 0; ; step++) {
      const pending = typographyUpdates(this.projection, scope).filter(({ segment }) => segment.type === 'ins');
      if (pending.length === 0) break;
      if (step >= initial.length) {
        return refuse('nie zastosowano: po zmianie typografii wstawka Asystenta nadal ma tekst do zmiany (sprawdzono reguły typografii jeszcze raz na tekście po zapisie); przywrócono stan sprzed typografii.');
      }
      // A wave is the longest prefix of the pending insertions (in document order) with distinct paragraphs: edits and
      // proposal records stay independent. Skipping a second insertion of a paragraph would reorder the waves.
      const seenAnchors = new Set<string>();
      const wave: TypographyUpdate[] = [];
      for (const item of pending) {
        if (seenAnchors.has(item.para.anchorId)) break;
        seenAnchors.add(item.para.anchorId);
        wave.push(item);
      }
      const refused = wave.length === 1
        ? await this.typographyInsertion(wave[0])
        : await this.typographyInsertionsBatched(wave, scope);
      if (refused) return refuse(refused);
    }
    model.docRevision += 1;
    return done('applied', initial.length);
  }

  /** Where a segment of the projection stands in folio's block: the block, and folio's offsets of [start, end). */
  private segmentPlace(para: ParagraphBlock, segment: TextSegment): { block: { id: string; text: string }; offsets: number[]; start: number; end: number } | string {
    const block = this.block(para.anchorId);
    const offsets = block ? mapParagraphOffsets(para, block.text) : null;
    if (!block || !offsets) return unpaired(para.anchorId);
    let start = 0;
    for (const seg of para.segments) {
      if (seg === segment) return { block, offsets, start, end: start + seg.text.length };
      if (seg.type !== 'del') start += seg.text.length;
    }
    return unpaired(para.anchorId);
  }

  /** folio's [from, to) for the projection's [start, end), or null when folio has text between (a note marker, a tab). */
  private static folioRange(offsets: readonly number[], start: number, end: number): [number, number] | null {
    if (end <= start) return null;
    const from = offsets[start];
    const to = offsets[end - 1] + 1;
    return to - from === end - start ? [from, to] : null;
  }

  private static typographyRefusal(anchorId: string): string {
    return `nie zastosowano: w akapicie ${anchorId} tekst do zmiany przez typografię nie leży w silniku folio w jednym ciągu (między znakami stoi znacznik przypisu, tabulator albo inny element; porównano tekst akapitu z tekstem bloku folio); przywrócono stan sprzed typografii.`;
  }

  /** Draft mode: the plain text of every paragraph as small direct replacements, right to left, in one step. */
  private async typographyPlain(updates: readonly TypographyUpdate[]): Promise<string | null> {
    const edits = new Map<string, { text: string; hunks: Array<{ from: number; to: number; text: string }> }>();
    for (const { para, segment, text } of updates) {
      const place = this.segmentPlace(para, segment);
      if (typeof place === 'string') return place;
      const entry = edits.get(place.block.id) ?? { text: place.block.text, hunks: [] };
      edits.set(place.block.id, entry);
      for (const hunk of textHunks(segment.text, text)) {
        // folio has no empty range: an insertion takes the character before it (or after it) along.
        let { start, end, text: replace } = hunk;
        if (start === end && start > 0) replace = segment.text[--start] + replace;
        else if (start === end) replace += segment.text[end++];
        const range = FolioEngineSession.folioRange(place.offsets, place.start + start, place.start + end);
        if (!range) return FolioEngineSession.typographyRefusal(para.anchorId);
        entry.hunks.push({ from: range[0], to: range[1], text: replace });
      }
    }
    return this.commit(ASSISTANT, (reviewer) => {
      for (const [blockId, entry] of edits) {
        let text = entry.text;
        for (const hunk of [...entry.hunks].sort((a, b) => b.from - a.from)) {
          const range = this.rangeHandle({ blockId, text, startOffset: hunk.from, endOffset: hunk.to });
          if (!range) return NO_RANGE;
          const refused = FolioEngineSession.skipped(reviewer.applyDocumentOperations(
            this.batch([{ id: 'typography', type: 'replaceRange', range, replace: hunk.text }]),
            { undefinedReferences: 'refuse', wordDiff: { granularity: 'character' } },
          ));
          if (refused) return refused;
          text = text.slice(0, hunk.from) + hunk.text + text.slice(hunk.to);
        }
      }
      return null;
    }, { parts: [], paragraphs: FolioEngineSession.touched([...edits.keys()]) });
  }

  /**
   * Batches non-overlapping insertions in distinct paragraphs into one commit with `batchRewriteMismatch`
   * post-condition verification. When batch verification fails, bisects down to `typographyInsertion` (which tries
   * 'after' -> 'before' -> 'pieces' per insertion) so the observable result, bytes, and proposal records match.
   */
  private async typographyInsertionsBatched(wave: readonly TypographyUpdate[], scope: TypographyScope): Promise<string | null> {
    if (wave.length === 0) return null;
    if (wave.length === 1) return this.typographyInsertion(wave[0]);

    const bisect = async (): Promise<string | null> => {
      const mid = Math.floor(wave.length / 2);
      const rightKeys = wave.slice(mid).map((u) => ({ anchorId: u.para.anchorId, ooxmlId: u.segment.ooxmlId }));
      const leftRefused = mid === 1
        ? await this.typographyInsertion(wave[0])
        : await this.typographyInsertionsBatched(wave.slice(0, mid), scope);
      if (leftRefused) return leftRefused;
      // Re-resolve the right half against the live projection rebuilt by the left half's commit.
      const live = typographyUpdates(this.projection, scope).filter(({ segment }) => segment.type === 'ins');
      const rightWave: TypographyUpdate[] = [];
      for (const key of rightKeys) {
        const match = live.find((u) => u.para.anchorId === key.anchorId && u.segment.ooxmlId === key.ooxmlId)
          ?? live.find((u) => u.para.anchorId === key.anchorId);
        if (match && !rightWave.includes(match)) rightWave.push(match);
      }
      if (rightWave.length === 0) return null;
      return rightWave.length === 1
        ? this.typographyInsertion(rightWave[0])
        : this.typographyInsertionsBatched(rightWave, scope);
    };

    const elements = collectForeignElements(await readForeignPackageParts(this.current), new Set([ASSISTANT]));
    const docXml = await documentXml(this.current);
    const changesById = new Map(this.folioChanges().map((change) => [change.id, change]));
    const prepared: Array<{
      update: TypographyUpdate;
      place: { block: { id: string; text: string }; offsets: number[]; start: number; end: number };
      id: number;
      range: [number, number];
      way: 'after' | 'before' | 'pieces';
      old?: { kind: string; text: string };
      beforeAnchorChangeIds: Set<string>;
    }> = [];

    for (const update of wave) {
      const { para, segment } = update;
      const place = this.segmentPlace(para, segment);
      if (typeof place === 'string') return bisect();
      const id = segment.ooxmlId && /^\d+$/.test(segment.ooxmlId) ? Number(segment.ooxmlId) : undefined;
      const range = FolioEngineSession.folioRange(place.offsets, place.start, place.end);
      if (id === undefined || !range) return bisect();
      const mismatch = rangeMismatch(para.anchorId, 'oldText', segment.text, place.block.text, range[0], range[1]);
      if (mismatch) return bisect();
      if (foreignBoundaryAtOwnInsertion(elements, 'word/document.xml', String(id))) {
        return `nie zastosowano: w akapicie ${para.anchorId} granica komentarza stoi we wstawce Asystenta albo tuż przy niej (sprawdzono znaczniki zakresu komentarza obok tekstu wstawki); zmiana typografii tej wstawki zmieniłaby tekst objęty komentarzem, więc jej nie zastosowano. Popraw typografię w Wordzie albo najpierw rozstrzygnij komentarz; przywrócono stan sprzed typografii.`;
      }
      const owner = (at: number) => {
        let offset = 0;
        for (const seg of para.segments) {
          if (seg.type === 'del') continue;
          if (at < offset + seg.text.length) return seg;
          offset += seg.text.length;
        }
        return undefined;
      };
      const plainAt = (at: number) => {
        const seg = owner(at);
        return Boolean(seg && seg.type === 'text' && !seg.rawInlineXml && !seg.changeId);
      };
      const movable = !FolioEngineSession.hasCommentRangeInXml(docXml, id);
      const way: 'after' | 'before' | 'pieces' =
        movable && place.end < place.offsets.length - 1 && plainAt(place.end) && place.offsets[place.end] === range[1]
          ? 'after'
          : movable && place.start > 0 && plainAt(place.start - 1) && place.offsets[place.start - 1] === range[0] - 1
            ? 'before'
            : 'pieces';
      const old = changesById.get(id);
      prepared.push({
        update,
        place,
        id,
        range,
        way,
        old: old ? { kind: String(old.type), text: old.text } : undefined,
        beforeAnchorChangeIds: this.paragraphChangeIds(para.anchorId),
      });
    }

    // Distinct w:id check (guards against split segments sharing one ooxmlId in the same batch).
    const replacements = new Map<number, string>();
    for (const item of prepared) {
      if (replacements.has(item.id)) return bisect();
      replacements.set(item.id, item.update.text);
    }

    const snapshotBefore = this.revisionSnapshot();
    const replace = (reviewer: FolioDocxReviewer, blockId: string, blockText: string, from: number, to: number, replacement: string) => {
      const handle = this.rangeHandle({ blockId, text: blockText, startOffset: from, endOffset: to });
      if (!handle) return NO_RANGE;
      return FolioEngineSession.skipped(reviewer.applyDocumentOperations(
        this.batch([{ id: 'typography', type: 'replaceRange', range: handle, replace: replacement }], 'tracked-changes'),
        { undefinedReferences: 'refuse', wordDiff: { granularity: 'character' } },
      ));
    };

    const refused = await this.commit(ASSISTANT, (reviewer) => {
      // Phase 1: remove all movable insertions in distinct blocks in a single applyDocumentOperations batch.
      const removeOps: Array<{ id: string; type: 'replaceRange'; range: NonNullable<ReturnType<typeof createFolioAITextRangeHandle>>; replace: string }> = [];
      const insertOps: Array<{ id: string; type: 'replaceRange'; range: NonNullable<ReturnType<typeof createFolioAITextRangeHandle>>; replace: string }> = [];
      const piecesItems: typeof prepared = [];
      for (let i = 0; i < prepared.length; i += 1) {
        const item = prepared[i];
        if (item.way === 'pieces') {
          piecesItems.push(item);
          continue;
        }
        const blockId = item.place.block.id;
        const blockText = item.place.block.text;
        const { range, way, update: { text } } = item;
        const removeHandle = this.rangeHandle({ blockId, text: blockText, startOffset: range[0], endOffset: range[1] });
        if (!removeHandle) return NO_RANGE;
        removeOps.push({ id: `typography_rm_${i}`, type: 'replaceRange', range: removeHandle, replace: '' });
        const rest = blockText.slice(0, range[0]) + blockText.slice(range[1]);
        const insertHandle = way === 'before'
          ? this.rangeHandle({ blockId, text: rest, startOffset: range[0] - 1, endOffset: range[0] })
          : this.rangeHandle({ blockId, text: rest, startOffset: range[0], endOffset: range[0] + 1 });
        if (!insertHandle) return NO_RANGE;
        insertOps.push({
          id: `typography_ins_${i}`,
          type: 'replaceRange',
          range: insertHandle,
          replace: way === 'before' ? rest[range[0] - 1] + text : text + rest[range[0]],
        });
      }
      if (removeOps.length > 0) {
        const removed = FolioEngineSession.skipped(reviewer.applyDocumentOperations(
          this.batch(removeOps, 'tracked-changes'),
          { undefinedReferences: 'refuse', wordDiff: { granularity: 'character' } },
        ));
        if (removed) return removed;
        const inserted = FolioEngineSession.skipped(reviewer.applyDocumentOperations(
          this.batch(insertOps, 'tracked-changes'),
          { undefinedReferences: 'refuse', wordDiff: { granularity: 'character' } },
        ));
        if (inserted) return inserted;
      }
      for (const item of piecesItems) {
        const blockId = item.place.block.id;
        let current = item.place.block.text;
        const { range, update: { segment, text } } = item;
        for (const hunk of textHunks(segment.text, text).reverse()) {
          let { start, end, text: replacement } = hunk;
          if (start === end && start > 0) replacement = segment.text[--start] + replacement;
          else if (start === end) replacement += segment.text[end++];
          const from = range[0] + start;
          const to = range[0] + end;
          const failed = replace(reviewer, blockId, current, from, to, replacement);
          if (failed) return failed;
          current = current.slice(0, from) + replacement + current.slice(to);
        }
      }
      return null;
    }, {
      parts: [],
      paragraphs: FolioEngineSession.touched(prepared.map((item) => item.place.block.id)),
      preserves: 'R',
      // Folio applies a range batch from the end of the document. Assign only this
      // wave's new revision IDs in reading order, as sequential rewrites would.
      transform: (beforeXml, afterXml) => {
        const previous = revisionTagIds(beforeXml);
        const fresh = [...revisionTagIds(afterXml)].filter((id) => !previous.has(id));
        if (fresh.every((id, i) => i === 0 || id > fresh[i - 1])) return afterXml;
        const ordered = [...fresh].sort((a, b) => a - b);
        return renumberRevisions(afterXml, new Map(fresh.map((id, i) => [id, ordered[i]])));
      },
      post: (beforeXml, afterXml) => {
        const mismatch = batchRewriteMismatch(beforeXml, afterXml, replacements, ASSISTANT);
        return mismatch ? `typography-batch:${mismatch}` : null;
      },
    });

    if (refused) return bisect();

    // Attribute removed and newly added revisions per paragraph so every proposal keeps its exact record.
    const after = this.revisionSnapshot();
    const allRemoved = [...snapshotBefore].filter((id) => !after.has(id));
    const allAdded = [...after].filter((id) => !snapshotBefore.has(id));
    const allAddedInProjection = [...this.changeIds()].filter((id) => !snapshotBefore.has(id));
    const afterFolioChanges = this.folioChanges();
    const folioChangeById = new Map(afterFolioChanges.map((change) => [change.id, change]));
    for (const item of prepared) {
      const removed = allRemoved.filter((id) => id === `chg_${item.id}` || item.beforeAnchorChangeIds.has(id));
      const afterAnchorChangeIds = this.paragraphChangeIds(item.update.para.anchorId);
      const addedInProjection = allAddedInProjection.filter((id) => afterAnchorChangeIds.has(id));
      const addedRevIds = new Set(addedInProjection.flatMap((id) => this.revisionIds(id)));
      const added = allAdded.filter((id) => {
        if (addedInProjection.includes(id)) return true;
        const m = /^chg_(\d+)$/.exec(id);
        return m ? addedRevIds.has(Number(m[1])) : false;
      });
      const addedRevisions = [...addedRevIds]
        .map((revId) => folioChangeById.get(revId))
        .filter((change): change is FolioReviewChange => Boolean(change))
        .map((change) => ({ kind: String(change.type), text: change.text }));
      this.applyMovedProposalRecord(removed, added, addedInProjection, item.old ? [item.old] : [], addedRevisions);
    }
    this.applyMetadata();
    return null;
  }

  private paragraphChangeIds(anchorId: string): Set<string> {
    const ids = new Set<string>();
    for (const para of paragraphsOf(this.projection)) {
      if (para.anchorId !== anchorId) continue;
      for (const seg of para.segments) if (seg.type !== 'text' && seg.changeId) ids.add(seg.changeId);
      if (para.trackedChangeId) ids.add(para.trackedChangeId);
    }
    return ids;
  }

  private static hasCommentRangeInXml(xml: string, id: number): boolean {
    const at = xml.search(new RegExp(`<w:ins\\b[^>]*\\bw:id="${id}"`));
    if (at < 0) return true;
    const open = Math.max(xml.lastIndexOf('<w:p>', at), xml.lastIndexOf('<w:p ', at));
    const close = xml.indexOf('</w:p>', at);
    return /<w:comment(?:RangeStart|RangeEnd)\b/.test(xml.slice(Math.max(open, 0), close < 0 ? xml.length : close));
  }

  /**
   * One insertion of the assistant rewritten as a tracked change: folio removes it (an author's own insertion goes
   * away without a trace) and inserts the new text next to a plain neighbouring character, so it is one insertion again.
   * Without such a neighbour the insertion is changed in place by small replacements (it may become several pieces;
   * each joins the proposal's record).
   */
  private async typographyInsertion({ para, segment, text }: TypographyUpdate): Promise<string | null> {
    const place = this.segmentPlace(para, segment);
    if (typeof place === 'string') return place;
    const id = segment.ooxmlId && /^\d+$/.test(segment.ooxmlId) ? Number(segment.ooxmlId) : undefined;
    const range = FolioEngineSession.folioRange(place.offsets, place.start, place.end);
    if (id === undefined || !range) return FolioEngineSession.typographyRefusal(para.anchorId);
    const mismatch = rangeMismatch(para.anchorId, 'oldText', segment.text, place.block.text, range[0], range[1]);
    if (mismatch) return mismatch;
    // R5b-C: folio's replaceRange does not keep a comment boundary that stands inside the insertion or right at it
    // (it puts the new text on the other side of the marker), so such an insertion is not rewritten at all. Another
    // author's comment counts as foreign here, the lawyer's too: refusing is allowed, a changed range is not.
    const elements = collectForeignElements(await readForeignPackageParts(this.current), new Set([ASSISTANT]));
    if (foreignBoundaryAtOwnInsertion(elements, 'word/document.xml', String(id))) {
      return `nie zastosowano: w akapicie ${para.anchorId} granica komentarza stoi we wstawce Asystenta albo tuż przy niej (sprawdzono znaczniki zakresu komentarza obok tekstu wstawki); zmiana typografii tej wstawki zmieniłaby tekst objęty komentarzem, więc jej nie zastosowano. Popraw typografię w Wordzie albo najpierw rozstrzygnij komentarz; przywrócono stan sprzed typografii.`;
    }
    const owner = (at: number) => {
      let offset = 0;
      for (const seg of para.segments) {
        if (seg.type === 'del') continue;
        if (at < offset + seg.text.length) return seg;
        offset += seg.text.length;
      }
      return undefined;
    };
    const plainAt = (at: number) => {
      const seg = owner(at);
      return Boolean(seg && seg.type === 'text' && !seg.rawInlineXml && !seg.changeId);
    };
    // folio's character diff pairs the neighbour with an equal character of the new text; when it pairs it with the
    // wrong one, the post-condition refuses that step and the next way is tried.
    const ways: Array<'after' | 'before' | 'pieces'> = [];
    // R5b-B1: 'after' and 'before' remove the insertion and insert it again next to a neighbour; folio then puts a
    // comment boundary that stood at the insertion (or inside it) on the remaining text, so the comment would cover
    // other text. In a paragraph with a comment range the insertion is only changed in place.
    const movable = !(await this.commentRangeAround(id));
    if (movable && place.end < place.offsets.length - 1 && plainAt(place.end) && place.offsets[place.end] === range[1]) ways.push('after');
    if (movable && place.start > 0 && plainAt(place.start - 1) && place.offsets[place.start - 1] === range[0] - 1) ways.push('before');
    ways.push('pieces');
    const blockId = place.block.id;
    const old = this.folioChanges().find((change) => change.id === id);
    const snapshotBefore = this.revisionSnapshot();
    const replace = (reviewer: FolioDocxReviewer, blockText: string, from: number, to: number, replacement: string) => {
      const handle = this.rangeHandle({ blockId, text: blockText, startOffset: from, endOffset: to });
      if (!handle) return NO_RANGE;
      return FolioEngineSession.skipped(reviewer.applyDocumentOperations(
        this.batch([{ id: 'typography', type: 'replaceRange', range: handle, replace: replacement }], 'tracked-changes'),
        { undefinedReferences: 'refuse', wordDiff: { granularity: 'character' } },
      ));
    };
    let refused: string | null = null;
    for (const way of ways) {
      refused = await this.commit(ASSISTANT, (reviewer) => {
        const blockText = place.block.text;
        if (way !== 'pieces') {
          const removed = replace(reviewer, blockText, range[0], range[1], '');
          if (removed) return removed;
          const rest = blockText.slice(0, range[0]) + blockText.slice(range[1]);
          return way === 'before'
            ? replace(reviewer, rest, range[0] - 1, range[0], rest[range[0] - 1] + text)
            : replace(reviewer, rest, range[0], range[0] + 1, text + rest[range[0]]);
        }
        let current = blockText;
        for (const hunk of textHunks(segment.text, text).reverse()) {
          let { start, end, text: replacement } = hunk;
          if (start === end && start > 0) replacement = segment.text[--start] + replacement;
          else if (start === end) replacement += segment.text[end++];
          const from = range[0] + start;
          const to = range[0] + end;
          const failed = replace(reviewer, current, from, to, replacement);
          if (failed) return failed;
          current = current.slice(0, from) + replacement + current.slice(to);
        }
        return null;
      }, {
        parts: [],
        paragraphs: FolioEngineSession.touched([blockId]),
        preserves: 'R',
        post: (beforeXml, afterXml) => {
          const mismatch = rewriteMismatch(beforeXml, afterXml, new Set([id]), text, ASSISTANT);
          if (!mismatch) return null;
          const what = mismatch === 'R' ? 'tekst oryginalny dokumentu'
            : mismatch === 'A' ? 'tekst po przyjęciu wszystkich zmian (inny niż wstawka z nową typografią)'
            : mismatch === 'others' ? 'inna nierozstrzygnięta zmiana (rodzaj, autor, tekst, miejsce)'
            : 'nowa zmiana nie jest samą wstawką Asystenta z tekstem po typografii';
          return `nie zastosowano: silnik folio zmieniłby przy typografii ${what} w akapicie ${para.anchorId} (porównano dokument przed i po, odczytany własnym parserem z word/document.xml); przywrócono stan sprzed typografii.`;
        },
      });
      if (!refused) break;
    }
    if (refused) return refused;
    this.moveProposalRecord(snapshotBefore, old ? [{ kind: String(old.type), text: old.text }] : []);
    return null;
  }

  /** R5b-B1: whether the paragraph that holds the insertion w:id `id` has a comment range marker. */
  private async commentRangeAround(id: number): Promise<boolean> {
    return FolioEngineSession.hasCommentRangeInXml(await documentXml(this.current), id);
  }

  /**
   * After a rewrite: the changes that left the document hand their place in every proposal's record to the changes
   * that came in, so the reason stays and a decision on the proposal still resolves all of it.
   */
  private moveProposalRecord(before: Set<string>, removedRevisions: ReadonlyArray<{ kind: string; text: string }>): void {
    const after = this.revisionSnapshot();
    const removed = [...before].filter((id) => !after.has(id));
    const added = [...after].filter((id) => !before.has(id));
    const addedInProjection = [...this.changeIds()].filter((id) => !before.has(id));
    const addedIds = new Set(added.flatMap((id) => this.revisionIds(id)));
    const addedRevisions = this.folioChanges()
      .filter((change) => addedIds.has(change.id))
      .map((change) => ({ kind: String(change.type), text: change.text }));
    this.applyMovedProposalRecord(removed, added, addedInProjection, removedRevisions, addedRevisions);
    this.applyMetadata();
  }

  private applyMovedProposalRecord(
    removed: readonly string[],
    added: readonly string[],
    addedInProjection: readonly string[],
    removedRevisions: ReadonlyArray<{ kind: string; text: string }>,
    addedRevisions: ReadonlyArray<{ kind: string; text: string }>,
  ): void {
    for (const [key, meta] of [...this.changeMeta]) {
      const group = meta.proposalChangeIds ?? [key];
      if (!removed.includes(key) && !group.some((id) => removed.includes(id))) continue;
      let revisions = meta.proposalRevisions;
      if (revisions) {
        revisions = [...revisions];
        for (const gone of removedRevisions) {
          const index = revisions.findIndex((revision) => revision.kind === gone.kind && revision.text === gone.text);
          if (index >= 0) revisions.splice(index, 1);
        }
        revisions.push(...addedRevisions);
      }
      const updated = {
        ...meta,
        proposalChangeIds: [...group.filter((id) => !removed.includes(id)), ...added],
        ...(revisions ? { proposalRevisions: revisions } : {}),
      };
      if (removed.includes(key)) {
        this.changeMeta.delete(key);
        for (const id of addedInProjection) this.changeMeta.set(id, updated);
      } else {
        this.changeMeta.set(key, updated);
      }
    }
  }

  setMode(mode: WorkMode): void {
    this.projection.mode = mode;
  }

  setCommentResolved(commentId: string, resolved: boolean): boolean {
    const thread = this.projection.comments.find((comment) => comment.id === commentId);
    const comment = this.folioComment(commentId);
    if (!thread || !comment) return false;
    const resolvedNow = this.reviewer.resolveComment(String(comment.id), { resolved });
    this.readCache = undefined;
    if (!resolvedNow) return false;
    this.resolved.set(commentId, resolved);
    thread.resolved = resolved || undefined;
    this.pending = true;
    this.projection.docRevision += 1;
    return true;
  }

  async serialize(): Promise<Uint8Array> {
    if (!this.pending) return this.opened && this.current === this.opened.withIds ? this.opened.original : this.current;
    let result = await this.reviewer.save({ repack: 'refuse' });
    let repack = false;
    if (result.type === 'repackRefused') {
      result = await this.reviewer.save({ repack: 'allow' });
      repack = true;
    }
    this.readCache = undefined;
    if (result.type === 'repackRefused') throw new ForeignInvariantError(REPACK_REFUSED);
    const bytes = await fromFolioView(new Uint8Array(result.buffer), this.utf16);
    // Resolving a thread touches only the comment parts; the same scope guard as for every operation. The hub turns
    // ForeignInvariantError into a refusal and returns the session to its last good bytes.
    const violation = await describeScopeViolation(this.current, bytes, { parts: COMMENT_PARTS, paragraphs: new Set(), repack });
    if (violation) throw new ForeignInvariantError(violation);
    return bytes;
  }

  async verify(written: Uint8Array): Promise<VerifiedBytes> {
    // The bytes read back from disk equal, byte for byte, the bytes this session produced and already parsed into
    // the projection after the operation: nothing new to read. Any other bytes are opened again by folio.
    const same = equalBytes(written, this.current);
    if (same && !this.pending) return { bytes: written };
    if (!this.pending && this.opened && this.current === this.opened.withIds && this.sameBytes(written, this.opened.original)) {
      return { bytes: this.opened.withIds };
    }
    const reread = await this.openReviewer(written, ASSISTANT);
    const blocks = reread.snapshot().blocks.length;
    if (blocks === 0 && this.folioBlocks().length > 0) {
      throw new Error('Po zapisie kopia robocza okazała się pusta.');
    }
    return { bytes: written };
  }

  markSaved(verified: VerifiedBytes, savedAt: string): void {
    this.good = verified.bytes;
    if (this.pending) {
      this.current = verified.bytes;
      this.pending = false;
    }
    this.projection.lastCheckpointAt = savedAt;
    this.saved = this.captureState();
  }

  async rollback(): Promise<void> {
    const state = this.saved;
    this.changeMeta = new Map(state.changeMeta);
    this.commentMeta = new Map(state.commentMeta);
    this.resolved = new Map(state.resolved);
    this.projection.docRevision = state.docRevision;
    this.projection.mode = state.mode;
    this.projection.lastCheckpointAt = state.lastCheckpointAt;
    // Always reopen the engine: a step that threw may have changed folio's memory before current/good moved.
    await this.restore(this.good);
  }

  /**
   * A16: metadata is keyed only by durable ids (`chg_<w:id>`, `c_<w:id>`), never by position (`p_003:Asystent`),
   * so after a restart a flag cannot move to another change. The keys are the ones the old engine also writes and
   * reads, so the case file stays readable by it and by Trop.
   */
  exportMetadata(): SessionMetadata {
    const changeReasons: SessionMetadata['changeReasons'] = {};
    const live = this.changeIds();
    for (const [id, meta] of this.changeMeta) if (live.has(id)) changeReasons[id] = meta;
    const commentMeta: SessionMetadata['commentMeta'] = {};
    const threads = new Set(this.projection.comments.flatMap((thread) => [thread.id, ...thread.replies.map((reply) => reply.id)]));
    for (const [id, meta] of this.commentMeta) {
      if (!threads.has(id)) continue;
      const resolved = this.resolved.get(id);
      commentMeta[id] = resolved === undefined ? meta : { ...meta, resolved };
    }
    for (const [id, resolved] of this.resolved) {
      if (!commentMeta[id] && threads.has(id)) {
        const thread = this.projection.comments.find((candidate) => candidate.id === id);
        if (thread) commentMeta[id] = { quote: thread.quote, category: thread.category, legalBasis: [], needsVerification: false, detectedCitations: [], resolved };
      }
    }
    return { changeReasons, commentMeta };
  }

  restorePersisted(state: { docRevision: number; mode: WorkMode; metadata: Partial<SessionMetadata> }): void {
    this.projection.docRevision = state.docRevision;
    this.projection.mode = state.mode;
    const durableChange = /^chg_\d+$/;
    const durableComment = /^c_\d+$/;
    // R5-2: what is stored is what is written back on the next save, so the legacy statuses (`checked-found`,
    // `not-found`) and the flag that follows from them are canonical from the moment they are read, as the old engine does.
    const canonical = <T extends { verifications?: CitationVerification[]; needsVerification: boolean }>(meta: T): T => {
      if (!meta.verifications) return meta;
      const verifications = normalizeCitationVerifications(meta.verifications);
      return {
        ...meta,
        verifications,
        needsVerification: verifications.length > 0 ? hasOpenVerificationFlag(verifications) : meta.needsVerification,
      };
    };
    for (const [id, meta] of Object.entries(state.metadata.changeReasons ?? {})) {
      if (durableChange.test(id)) this.changeMeta.set(id, canonical(meta));
    }
    for (const [id, stored] of Object.entries(state.metadata.commentMeta ?? {})) {
      if (!durableComment.test(id)) continue;
      const meta = canonical(stored);
      if (meta.replies) {
        meta.replies = Object.fromEntries(Object.entries(meta.replies).map(([replyId, reply]) => [replyId, canonical(reply)]));
      }
      this.commentMeta.set(id, meta);
      if (meta.resolved !== undefined) this.resolved.set(id, meta.resolved);
    }
    this.applyMetadata();
    this.saved = this.captureState();
  }
}

function collectFlowContainersOutsideFallback(xml: string): { body?: XmlElementSpan; cells: XmlElementSpan[] } {
  let body: XmlElementSpan | undefined;
  const cells: XmlElementSpan[] = [];
  const visit = (element: XmlElementSpan): void => {
    if (element.name === 'mc:Fallback' || element.name.endsWith(':Fallback')) return;
    if (element.name === 'w:body' && !body) body = element;
    if (element.name === 'w:tc') cells.push(element);
    for (const child of element.children) visit(child);
  };
  for (const root of indexXmlElements(xml)) visit(root);
  return { body, cells };
}

function lastFlowBlockElement(children: readonly XmlElementSpan[]): XmlElementSpan | undefined {
  for (let i = children.length - 1; i >= 0; i -= 1) {
    const child = children[i]!;
    if (child.name === 'w:p' || child.name === 'w:tbl') return child;
    if (child.name === 'w:sdt') {
      const content = child.children.find((c) => c.name === 'w:sdtContent');
      const nested = content && lastFlowBlockElement(content.children);
      if (nested !== undefined) return nested;
    }
    if (child.name === 'w:customXml') {
      const nested = lastFlowBlockElement(child.children);
      if (nested !== undefined) return nested;
    }
  }
  return undefined;
}

function lastFlowBlock(children: readonly XmlElementSpan[]): 'paragraph' | 'table' | undefined {
  const el = lastFlowBlockElement(children);
  if (!el) return undefined;
  return el.name === 'w:p' ? 'paragraph' : 'table';
}

const FOLIO_COMMENT_REF_PREFIX = '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference ';

function commentReferenceIdOfRun(xml: string, run: XmlElementSpan): string | undefined {
  if (run.name !== 'w:r') return undefined;
  const children = run.children;
  let ref: XmlElementSpan | undefined;
  if (children.length === 1 && children[0]!.name === 'w:commentReference') {
    ref = children[0];
  } else if (children.length === 2 && children[0]!.name === 'w:rPr' && children[1]!.name === 'w:commentReference') {
    ref = children[1];
  } else {
    return undefined;
  }
  let cursor = run.openEnd;
  for (const child of children) {
    if (xml.slice(cursor, child.start).trim() !== '') return undefined;
    cursor = child.end;
  }
  if (xml.slice(cursor, run.closeStart).trim() !== '') return undefined;
  const openTag = xml.slice(ref.start, ref.openEnd);
  const match = /\sw:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(openTag);
  return match ? unescapeXml(match[1] ?? match[2] ?? '') : undefined;
}

function hasDecidedRevisionInside(xml: string, span: XmlElementSpan, decided: ReadonlySet<number>): boolean {
  if (decided.size === 0) return false;
  const walk = (el: XmlElementSpan): boolean => {
    const open = xml.slice(el.start, el.openEnd);
    const idMatch = /\sw:id\s*=\s*(?:"(\d+)"|'(\d+)')/.exec(open);
    if (idMatch && el.name !== 'w:commentReference' && decided.has(Number(idMatch[1] ?? idMatch[2]))) {
      return true;
    }
    return el.children.some(walk);
  };
  return span.children.some(walk);
}

function hasRichRunProps(xml: string, run: XmlElementSpan): boolean {
  const rPr = run.children[0];
  if (!rPr || rPr.name !== 'w:rPr') return false;
  const open = xml.slice(rPr.start, rPr.openEnd);
  if (/\s[^\s=/>]+\s*=/.test(open.slice('<w:rPr'.length))) return true;
  if (rPr.children.length === 0) return false;
  return !(rPr.children.length === 1 && rPr.children[0]!.name === 'w:rStyle');
}

/**
 * Folio's paragraph serializer rewrites any `<w:commentReference>` run in a touched paragraph to a hardcoded
 * `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="..."/></w:r>`, dropping Word's
 * original `<w:rPr>` (localized style such as `Odwoaniedokomentarza`, font/lang properties, `w:rsidR`, or tracked
 * `w:rPrChange`). When that run sits inside a tracked revision (`w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`) or carries
 * run properties beyond a bare `w:rStyle`, that lossy rewrite alters the foreign element and makes the
 * foreign-invariant guard refuse operations on the paragraph. Restore each uniquely matched pre-existing pure
 * `<w:commentReference>` run byte-for-byte from `beforeXml` in those cases.
 */
function restoreCommentReferenceRunsXml(
  beforeXml: string,
  afterXml: string,
  decided?: ReadonlySet<number>,
): string {
  if (!afterXml.includes(FOLIO_COMMENT_REF_PREFIX) || !beforeXml.includes('commentReference')) {
    return afterXml;
  }
  const beforeRuns = new Map<string, string | null>();
  const recordBefore = (el: XmlElementSpan, inRevision: boolean): void => {
    if (el.name === 'w:commentReference') {
      const openTag = beforeXml.slice(el.start, el.openEnd);
      const match = /\sw:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(openTag);
      const id = match ? unescapeXml(match[1] ?? match[2] ?? '') : undefined;
      if (id !== undefined) beforeRuns.set(id, null);
      return;
    }
    if (el.name === 'w:r') {
      const id = commentReferenceIdOfRun(beforeXml, el);
      if (id !== undefined) {
        const needsRestore = inRevision || hasRichRunProps(beforeXml, el);
        if (!needsRestore || beforeRuns.has(id) || (decided && hasDecidedRevisionInside(beforeXml, el, decided))) {
          beforeRuns.set(id, null);
        } else {
          beforeRuns.set(id, beforeXml.slice(el.start, el.end));
        }
        return;
      }
    }
    const nextInRev = inRevision || el.name === 'w:ins' || el.name === 'w:del' || el.name === 'w:moveFrom' || el.name === 'w:moveTo';
    for (const child of el.children) recordBefore(child, nextInRev);
  };
  for (const root of indexXmlElements(beforeXml)) recordBefore(root, false);
  if (beforeRuns.size === 0) return afterXml;

  const afterCounts = new Map<string, number>();
  const afterCandidates: Array<{ id: string; span: XmlElementSpan }> = [];
  const collectAfter = (el: XmlElementSpan): void => {
    if (el.name === 'w:commentReference') {
      const openTag = afterXml.slice(el.start, el.openEnd);
      const match = /\sw:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(openTag);
      const id = match ? unescapeXml(match[1] ?? match[2] ?? '') : undefined;
      if (id !== undefined) afterCounts.set(id, (afterCounts.get(id) ?? 0) + 1);
      return;
    }
    if (el.name === 'w:r') {
      const id = commentReferenceIdOfRun(afterXml, el);
      if (id !== undefined) {
        afterCounts.set(id, (afterCounts.get(id) ?? 0) + 1);
        const outer = afterXml.slice(el.start, el.end);
        const synthetic = `${FOLIO_COMMENT_REF_PREFIX}w:id="${escapeXml(id)}"/></w:r>`;
        if (outer === synthetic) {
          afterCandidates.push({ id, span: el });
        }
        return;
      }
    }
    for (const child of el.children) collectAfter(child);
  };
  for (const root of indexXmlElements(afterXml)) collectAfter(root);

  const edits: XmlEdit[] = [];
  for (const { id, span } of afterCandidates) {
    if (afterCounts.get(id) !== 1) continue;
    const original = beforeRuns.get(id);
    if (!original) continue;
    if (original === afterXml.slice(span.start, span.end)) continue;
    edits.push({ span, replacement: original });
  }
  return edits.length === 0 ? afterXml : applyXmlEdits(afterXml, edits);
}

const REVISION_WRAPPER_TAGS = new Set(['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo']);
const TRANSPARENT_INLINE_CONTAINERS = new Set(['w:sdt', 'w:sdtContent', 'w:hyperlink', 'w:smartTag', 'w:fldSimple']);

type MarkerKind = 'start' | 'end' | 'ref';

function countCommentMarkersInXml(xml: string): Map<string, Record<MarkerKind, number>> {
  const counts = new Map<string, Record<MarkerKind, number>>();
  if (!xml.includes('comment')) return counts;
  const bump = (id: string | undefined, kind: MarkerKind) => {
    if (id === undefined) return;
    let row = counts.get(id);
    if (!row) {
      row = { start: 0, end: 0, ref: 0 };
      counts.set(id, row);
    }
    row[kind] += 1;
  };
  const visit = (el: XmlElementSpan): void => {
    if (el.name === 'mc:Fallback' || el.name.endsWith(':Fallback')) return;
    if (el.name === 'w:commentRangeStart') {
      bump(xmlAttribute(xml.slice(el.start, el.openEnd), 'w:id'), 'start');
      return;
    }
    if (el.name === 'w:commentRangeEnd') {
      bump(xmlAttribute(xml.slice(el.start, el.openEnd), 'w:id'), 'end');
      return;
    }
    if (el.name === 'w:commentReference') {
      bump(xmlAttribute(xml.slice(el.start, el.openEnd), 'w:id'), 'ref');
      return;
    }
    for (const child of el.children) visit(child);
  };
  for (const root of indexXmlElements(xml)) visit(root);
  return counts;
}

interface MissingMarkerRecord {
  commentId: string;
  kind: MarkerKind;
  survivingBefore: number;
  survivingMarkersBefore: number;
  markerXml: string;
  docOrder: number;
  enclosingUndecidedRev?: string;
}

interface BeforeParagraphInfo {
  paraId?: string;
  containerId: number;
  markRemoved: boolean;
  survivingUnits: number;
  trailingSurvivingMarkers: number;
  markers: MissingMarkerRecord[];
}

/**
 * D15 pure XML repair for `word/document.xml`: restores comment markers (`w:commentRangeStart`, `w:commentRangeEnd`,
 * `w:commentReference` runs) that folio dropped because rejecting an insertion or accepting a deletion emptied their
 * entire range. Each restored marker is placed at its exact surviving-character offset (splitting a merged `<w:r>`
 * cleanly when needed, preserving `<w:rPr>` and `xml:space="preserve"`), in original document order.
 */
export function restoreDroppedCommentsXml(
  beforeXml: string,
  afterXml: string,
  decided: ReadonlySet<number>,
  action: 'accept' | 'reject',
): { xml: string; restored: boolean } {
  if (decided.size === 0 || !beforeXml.includes('comment')) return { xml: afterXml, restored: false };

  const beforeCounts = countCommentMarkersInXml(beforeXml);
  if (beforeCounts.size === 0) return { xml: afterXml, restored: false };
  const afterCounts = countCommentMarkersInXml(afterXml);

  const missing = new Map<string, Record<MarkerKind, number>>();
  for (const [id, b] of beforeCounts) {
    const a = afterCounts.get(id) ?? { start: 0, end: 0, ref: 0 };
    const ds = Math.max(0, b.start - a.start);
    const de = Math.max(0, b.end - a.end);
    const dr = Math.max(0, b.ref - a.ref);
    if (ds > 0 || de > 0 || dr > 0) missing.set(id, { start: ds, end: de, ref: dr });
  }
  if (missing.size === 0) return { xml: afterXml, restored: false };

  const remainingMissing = new Map<string, Record<MarkerKind, number>>();
  for (const [id, row] of missing) remainingMissing.set(id, { ...row });
  const consumeMissing = (id: string | undefined, kind: MarkerKind): boolean => {
    if (id === undefined) return false;
    const row = remainingMissing.get(id);
    if (!row || row[kind] <= 0) return false;
    row[kind] -= 1;
    return true;
  };

  // 1. Walk beforeXml to locate every missing marker relative to surviving units & surviving markers.
  const beforePrefixes = w14Prefixes(beforeXml);
  const paragraphs: BeforeParagraphInfo[] = [];
  let nextContainerId = 1;
  const containerStack: number[] = [0];
  let nextDocOrder = 0;

  const isFlowContainer = (name: string) => name === 'w:tc' || name === 'w:txbxContent';

  const walkBefore = (
    el: XmlElementSpan,
    para: BeforeParagraphInfo | undefined,
    insIds: number[],
    delIds: number[],
    undecidedRev: string | undefined,
    parentName: string,
  ): void => {
    if (el.name === 'mc:Fallback' || el.name.endsWith(':Fallback')) return;
    if (el.name === 'w:p') {
      const open = beforeXml.slice(el.start, el.openEnd);
      const pPr = el.children.find((child) => child.name === 'w:pPr');
      let markRemoved = false;
      if (pPr) {
        const rPr = pPr.children.find((child) => child.name === 'w:rPr');
        for (const ch of rPr?.children ?? []) {
          if (action === 'accept' && ch.name === 'w:del') {
            const id = Number(xmlAttribute(beforeXml.slice(ch.start, ch.openEnd), 'w:id') ?? -1);
            if (decided.has(id)) markRemoved = true;
          } else if (action === 'reject' && ch.name === 'w:ins') {
            const id = Number(xmlAttribute(beforeXml.slice(ch.start, ch.openEnd), 'w:id') ?? -1);
            if (decided.has(id)) markRemoved = true;
          }
        }
      }
      const info: BeforeParagraphInfo = {
        paraId: w14ParaIdOf(open, beforePrefixes),
        containerId: containerStack[containerStack.length - 1]!,
        markRemoved,
        survivingUnits: 0,
        trailingSurvivingMarkers: 0,
        markers: [],
      };
      for (const child of el.children) {
        if (child.name === 'w:pPr') continue;
        walkBefore(child, info, [], [], undefined, 'w:p');
      }
      paragraphs.push(info);
      return;
    }

    if (isFlowContainer(el.name)) {
      containerStack.push(nextContainerId++);
      for (const child of el.children) walkBefore(child, undefined, [], [], undefined, el.name);
      containerStack.pop();
      return;
    }

    if (!para) {
      for (const child of el.children) walkBefore(child, undefined, insIds, delIds, undecidedRev, el.name);
      return;
    }

    const isRemovedNow = () =>
      action === 'reject' ? insIds.some((id) => decided.has(id)) : delIds.some((id) => decided.has(id));

    if (REVISION_WRAPPER_TAGS.has(el.name)) {
      const idStr = xmlAttribute(beforeXml.slice(el.start, el.openEnd), 'w:id');
      const id = Number(idStr ?? -1);
      const isIns = el.name === 'w:ins' || el.name === 'w:moveTo';
      const nextIns = isIns ? [...insIds, id] : insIds;
      const nextDel = isIns ? delIds : [...delIds, id];
      const nextUndecided = !decided.has(id) && idStr !== undefined ? `${el.name}:${idStr}` : undecidedRev;
      for (const child of el.children) walkBefore(child, para, nextIns, nextDel, nextUndecided, el.name);
      return;
    }

    if (el.name === 'w:commentRangeStart' || el.name === 'w:commentRangeEnd') {
      const kind: MarkerKind = el.name === 'w:commentRangeStart' ? 'start' : 'end';
      const id = xmlAttribute(beforeXml.slice(el.start, el.openEnd), 'w:id');
      if (id !== undefined && consumeMissing(id, kind)) {
        para.markers.push({
          commentId: id,
          kind,
          survivingBefore: para.survivingUnits,
          survivingMarkersBefore: para.trailingSurvivingMarkers,
          markerXml: beforeXml.slice(el.start, el.end),
          docOrder: nextDocOrder++,
          enclosingUndecidedRev: !isRemovedNow() ? undecidedRev : undefined,
        });
      } else {
        para.trailingSurvivingMarkers += 1;
      }
      return;
    }

    if (el.name === 'w:r') {
      const pureRefId = commentReferenceIdOfRun(beforeXml, el);
      if (pureRefId !== undefined) {
        if (consumeMissing(pureRefId, 'ref')) {
          para.markers.push({
            commentId: pureRefId,
            kind: 'ref',
            survivingBefore: para.survivingUnits,
            survivingMarkersBefore: para.trailingSurvivingMarkers,
            markerXml: beforeXml.slice(el.start, el.end),
            docOrder: nextDocOrder++,
            enclosingUndecidedRev: !isRemovedNow() ? undecidedRev : undefined,
          });
        } else {
          para.trailingSurvivingMarkers += 1;
        }
        return;
      }
      const rPr = el.children.find((child) => child.name === 'w:rPr');
      const rOpen = beforeXml.slice(el.start, el.openEnd);
      const rPrXml = rPr ? beforeXml.slice(rPr.start, rPr.end) : '';
      for (const child of el.children) {
        if (child.name === 'w:rPr') continue;
        if (child.name === 'w:commentReference') {
          const refId = xmlAttribute(beforeXml.slice(child.start, child.openEnd), 'w:id');
          if (refId !== undefined && consumeMissing(refId, 'ref')) {
            para.markers.push({
              commentId: refId,
              kind: 'ref',
              survivingBefore: para.survivingUnits,
              survivingMarkersBefore: para.trailingSurvivingMarkers,
              markerXml: `${rOpen}${rPrXml}${beforeXml.slice(child.start, child.end)}</w:r>`,
              docOrder: nextDocOrder++,
              enclosingUndecidedRev: !isRemovedNow() ? undecidedRev : undefined,
            });
          } else {
            para.trailingSurvivingMarkers += 1;
          }
          continue;
        }
        walkBefore(child, para, insIds, delIds, undecidedRev, 'w:r');
      }
      return;
    }

    if (el.name === 'w:commentReference') {
      const refId = xmlAttribute(beforeXml.slice(el.start, el.openEnd), 'w:id');
      if (refId !== undefined && consumeMissing(refId, 'ref')) {
        para.markers.push({
          commentId: refId,
          kind: 'ref',
          survivingBefore: para.survivingUnits,
          survivingMarkersBefore: para.trailingSurvivingMarkers,
          markerXml: `<w:r>${beforeXml.slice(el.start, el.end)}</w:r>`,
          docOrder: nextDocOrder++,
          enclosingUndecidedRev: !isRemovedNow() ? undecidedRev : undefined,
        });
      } else {
        para.trailingSurvivingMarkers += 1;
      }
      return;
    }

    if (el.name === 'w:t' || el.name === 'w:delText') {
      if (!isRemovedNow()) {
        const text = unescapeXml(beforeXml.slice(el.openEnd, el.closeStart).replace(/<[^>]*>/g, ''));
        if (text.length > 0) {
          para.survivingUnits += text.length;
          para.trailingSurvivingMarkers = 0;
        }
      }
      return;
    }

    if (parentName === 'w:r' && INLINE_CONTENT_TAGS.has(el.name)) {
      if (!isRemovedNow()) {
        para.survivingUnits += 1;
        para.trailingSurvivingMarkers = 0;
      }
      return;
    }

    for (const child of el.children) walkBefore(child, para, insIds, delIds, undecidedRev, el.name);
  };

  for (const root of indexXmlElements(beforeXml)) walkBefore(root, undefined, [], [], undefined, '');

  // Ensure every missing marker was located in a paragraph.
  for (const row of remainingMissing.values()) {
    if (row.start > 0 || row.end > 0 || row.ref > 0) return { xml: afterXml, restored: false };
  }

  // 2. Group paragraphs by container into merged chains (following removed paragraph marks).
  const byContainer = new Map<number, BeforeParagraphInfo[]>();
  for (const p of paragraphs) {
    const list = byContainer.get(p.containerId) ?? [];
    list.push(p);
    byContainer.set(p.containerId, list);
  }

  const afterPrefixes = w14Prefixes(afterXml);
  const afterParaById = new Map<string, XmlElementSpan>();
  const indexAfterParas = (el: XmlElementSpan): void => {
    if (el.name === 'mc:Fallback' || el.name.endsWith(':Fallback')) return;
    if (el.name === 'w:p') {
      const id = w14ParaIdOf(afterXml.slice(el.start, el.openEnd), afterPrefixes);
      if (id && !afterParaById.has(id)) afterParaById.set(id, el);
    }
    for (const child of el.children) indexAfterParas(child);
  };
  for (const root of indexXmlElements(afterXml)) indexAfterParas(root);

  const edits: XmlEdit[] = [];

  for (const containerParas of byContainer.values()) {
    let i = 0;
    while (i < containerParas.length) {
      const chain: BeforeParagraphInfo[] = [containerParas[i]!];
      while (chain[chain.length - 1]!.markRemoved && i + 1 < containerParas.length) {
        i += 1;
        chain.push(containerParas[i]!);
      }
      i += 1;

      const chainMarkers: MissingMarkerRecord[] = [];
      let accUnits = 0;
      let accMarkers = 0;
      for (const p of chain) {
        for (const m of p.markers) {
          chainMarkers.push({
            ...m,
            survivingBefore: accUnits + m.survivingBefore,
            survivingMarkersBefore: m.survivingBefore === 0 ? accMarkers + m.survivingMarkersBefore : m.survivingMarkersBefore,
          });
        }
        if (p.survivingUnits > 0) {
          accUnits += p.survivingUnits;
          accMarkers = p.trailingSurvivingMarkers;
        } else {
          accMarkers += p.trailingSurvivingMarkers;
        }
      }
      if (chainMarkers.length === 0) continue;

      const matchedTargets = [...new Set(
        chain
          .map((p) => (p.paraId ? afterParaById.get(p.paraId) : undefined))
          .filter((span): span is XmlElementSpan => span !== undefined),
      )];
      if (matchedTargets.length !== 1) return { xml: afterXml, restored: false };
      const targetPara = matchedTargets[0]!;

      const paraEdits = planParagraphMarkerInsertions(afterXml, targetPara, chainMarkers);
      if (!paraEdits) return { xml: afterXml, restored: false };
      edits.push(...paraEdits);
    }
  }

  if (edits.length === 0) return { xml: afterXml, restored: false };
  return { xml: applyXmlEdits(afterXml, edits), restored: true };
}

interface InsertionTask {
  units: number;
  markers: number;
  enclosingUndecidedRev?: string;
  xml: string;
}

function subtreeContentStats(xml: string, root: XmlElementSpan): { units: number; trailingMarkers: number } {
  let units = 0;
  let trailingMarkers = 0;
  const walk = (el: XmlElementSpan, parentName: string): void => {
    if (el.name === 'mc:Fallback' || el.name.endsWith(':Fallback')) return;
    if (el.name === 'w:commentRangeStart' || el.name === 'w:commentRangeEnd' || el.name === 'w:commentReference') {
      trailingMarkers += 1;
      return;
    }
    if (el.name === 'w:t' || el.name === 'w:delText') {
      const text = unescapeXml(xml.slice(el.openEnd, el.closeStart).replace(/<[^>]*>/g, ''));
      if (text.length > 0) {
        units += text.length;
        trailingMarkers = 0;
      }
      return;
    }
    if (parentName === 'w:r' && INLINE_CONTENT_TAGS.has(el.name)) {
      units += 1;
      trailingMarkers = 0;
      return;
    }
    for (const child of el.children) walk(child, el.name);
  };
  walk(root, '');
  return { units, trailingMarkers };
}

/**
 * Orders markers collapsing at the same text point so every point-collapsed comment emits its
 * `<w:commentRangeStart/>` immediately followed by `<w:commentRangeEnd/>` and `<w:r><w:commentReference/></w:r>`
 * (non-interleaved, per D15 and folio's canonical inline projection).
 */
function serializePointMarkers(group: readonly MissingMarkerRecord[]): string {
  const byId = new Map<string, MissingMarkerRecord[]>();
  for (const m of group) {
    const list = byId.get(m.commentId) ?? [];
    list.push(m);
    byId.set(m.commentId, list);
  }
  const collapsedIds = new Set<string>();
  for (const [id, list] of byId) {
    if (list.some((m) => m.kind === 'start') && list.some((m) => m.kind === 'end')) {
      collapsedIds.add(id);
    }
  }
  const kindRank: Record<MarkerKind, number> = { start: 0, end: 1, ref: 2 };
  const emitted = new Set<string>();
  const out: string[] = [];
  for (const m of group) {
    if (collapsedIds.has(m.commentId)) {
      if (emitted.has(m.commentId)) continue;
      emitted.add(m.commentId);
      const list = [...byId.get(m.commentId)!].sort((a, b) => kindRank[a.kind] - kindRank[b.kind] || a.docOrder - b.docOrder);
      for (const item of list) out.push(item.markerXml);
    } else {
      out.push(m.markerXml);
    }
  }
  return out.join('');
}

function planParagraphMarkerInsertions(
  xml: string,
  paraSpan: XmlElementSpan,
  rawMarkers: readonly MissingMarkerRecord[],
): XmlEdit[] | null {
  const sorted = [...rawMarkers].sort(
    (a, b) => a.survivingBefore - b.survivingBefore || a.survivingMarkersBefore - b.survivingMarkersBefore || a.docOrder - b.docOrder,
  );
  const grouped: Array<{ units: number; markers: number; enclosingUndecidedRev?: string; items: MissingMarkerRecord[] }> = [];
  for (const m of sorted) {
    const prev = grouped[grouped.length - 1];
    if (
      prev &&
      prev.units === m.survivingBefore &&
      prev.markers === m.survivingMarkersBefore &&
      prev.enclosingUndecidedRev === m.enclosingUndecidedRev
    ) {
      prev.items.push(m);
    } else {
      grouped.push({
        units: m.survivingBefore,
        markers: m.survivingMarkersBefore,
        enclosingUndecidedRev: m.enclosingUndecidedRev,
        items: [m],
      });
    }
  }
  const tasks: InsertionTask[] = grouped.map((g) => ({
    units: g.units,
    markers: g.markers,
    enclosingUndecidedRev: g.enclosingUndecidedRev,
    xml: serializePointMarkers(g.items),
  }));

  // Self-closing empty <w:p .../>
  if (paraSpan.closeStart === paraSpan.end) {
    if (tasks.some((t) => t.units !== 0 || t.markers !== 0 || t.enclosingUndecidedRev !== undefined)) return null;
    const open = xml.slice(paraSpan.start, paraSpan.end).replace(/\s*\/>$/, '>');
    return [{ span: paraSpan, replacement: `${open}${tasks.map((t) => t.xml).join('')}</w:p>` }];
  }

  const edits: XmlEdit[] = [];
  let taskIdx = 0;
  let curUnits = 0;
  let curMarkers = 0;

  const flushAt = (pos: number, currentRev: string | undefined): void => {
    let chunk = '';
    while (taskIdx < tasks.length) {
      const task = tasks[taskIdx]!;
      if (task.units !== curUnits || task.markers !== curMarkers) break;
      if (task.enclosingUndecidedRev !== undefined && task.enclosingUndecidedRev !== currentRev) break;
      chunk += task.xml;
      taskIdx += 1;
    }
    if (chunk) edits.push({ span: { start: pos, end: pos }, replacement: chunk });
  };

  const splitRunWithTasks = (runSpan: XmlElementSpan, currentRev: string | undefined): boolean => {
    const rOpen = xml.slice(runSpan.start, runSpan.openEnd);
    const rPr = runSpan.children.find((child) => child.name === 'w:rPr');
    const rPrXml = rPr ? xml.slice(rPr.start, rPr.end) : '';
    const pieces: string[] = [];
    let currentBody = '';
    const emitCurrentRun = () => {
      if (currentBody !== '') {
        pieces.push(`${rOpen}${rPrXml}${currentBody}</w:r>`);
        currentBody = '';
      }
    };
    const popMatchingHere = (): string => {
      let chunk = '';
      while (taskIdx < tasks.length) {
        const task = tasks[taskIdx]!;
        if (task.units !== curUnits || task.markers !== curMarkers) break;
        if (task.enclosingUndecidedRev !== undefined && task.enclosingUndecidedRev !== currentRev) break;
        chunk += task.xml;
        taskIdx += 1;
      }
      return chunk;
    };

    for (const child of runSpan.children) {
      if (child.name === 'w:rPr') continue;
      if (child.name === 'w:t' || child.name === 'w:delText') {
        const text = unescapeXml(xml.slice(child.openEnd, child.closeStart).replace(/<[^>]*>/g, ''));
        if (text.length === 0) {
          currentBody += xml.slice(child.start, child.end);
          continue;
        }
        let posInText = 0;
        while (posInText < text.length) {
          const nextTask = tasks[taskIdx];
          if (
            nextTask &&
            nextTask.markers === 0 &&
            (nextTask.enclosingUndecidedRev === undefined || nextTask.enclosingUndecidedRev === currentRev) &&
            nextTask.units > curUnits &&
            nextTask.units < curUnits + (text.length - posInText)
          ) {
            const take = nextTask.units - curUnits;
            const left = text.slice(posInText, posInText + take);
            currentBody += `<${child.name} xml:space="preserve">${escapeXml(left)}</${child.name}>`;
            emitCurrentRun();
            curUnits += take;
            curMarkers = 0;
            posInText += take;
            pieces.push(popMatchingHere());
          } else {
            const rest = text.slice(posInText);
            currentBody += posInText === 0
              ? xml.slice(child.start, child.end)
              : `<${child.name} xml:space="preserve">${escapeXml(rest)}</${child.name}>`;
            curUnits += rest.length;
            curMarkers = 0;
            posInText = text.length;
          }
        }
        continue;
      }
      if (child.name === 'w:commentReference') {
        const pre = popMatchingHere();
        if (pre) {
          emitCurrentRun();
          pieces.push(pre);
        }
        currentBody += xml.slice(child.start, child.end);
        curMarkers += 1;
        continue;
      }
      if (INLINE_CONTENT_TAGS.has(child.name)) {
        const pre = popMatchingHere();
        if (pre) {
          emitCurrentRun();
          pieces.push(pre);
        }
        currentBody += xml.slice(child.start, child.end);
        curUnits += 1;
        curMarkers = 0;
        continue;
      }
      currentBody += xml.slice(child.start, child.end);
    }
    emitCurrentRun();
    edits.push({ span: runSpan, replacement: pieces.join('') });
    return true;
  };

  const walkChildren = (children: readonly XmlElementSpan[], initialPos: number, currentRev: string | undefined): number => {
    let cursorPos = initialPos;
    flushAt(cursorPos, currentRev);
    for (const child of children) {
      if (child.name === 'w:pPr' || child.name === 'mc:Fallback' || child.name.endsWith(':Fallback')) continue;
      flushAt(cursorPos, currentRev);

      if (child.name === 'w:commentRangeStart' || child.name === 'w:commentRangeEnd') {
        curMarkers += 1;
        cursorPos = child.end;
        flushAt(cursorPos, currentRev);
        continue;
      }

      if (child.name === 'w:r') {
        if (commentReferenceIdOfRun(xml, child) !== undefined) {
          curMarkers += 1;
          cursorPos = child.end;
          flushAt(cursorPos, currentRev);
          continue;
        }
        const stats = subtreeContentStats(xml, child);
        const nextTask = tasks[taskIdx];
        const needsSplit = Boolean(
          nextTask &&
          (nextTask.enclosingUndecidedRev === undefined || nextTask.enclosingUndecidedRev === currentRev) &&
          (
            (stats.units > 0 && nextTask.units > curUnits && nextTask.units < curUnits + stats.units) ||
            (stats.trailingMarkers > 0 && nextTask.units === curUnits + stats.units && nextTask.markers > (stats.units > 0 ? 0 : curMarkers))
          ),
        );
        if (needsSplit) {
          if (!splitRunWithTasks(child, currentRev)) return -1;
        } else {
          if (stats.units > 0) {
            curUnits += stats.units;
            curMarkers = stats.trailingMarkers;
          } else {
            curMarkers += stats.trailingMarkers;
          }
        }
        cursorPos = child.end;
        flushAt(cursorPos, currentRev);
        continue;
      }

      if (REVISION_WRAPPER_TAGS.has(child.name)) {
        const revId = xmlAttribute(xml.slice(child.start, child.openEnd), 'w:id');
        const revKey = revId !== undefined ? `${child.name}:${revId}` : currentRev;
        const stats = subtreeContentStats(xml, child);
        const nextTask = tasks[taskIdx];
        const shouldDescend = Boolean(
          nextTask && (
            nextTask.enclosingUndecidedRev === revKey ||
            (stats.units > 0 && nextTask.units < curUnits + stats.units) ||
            (stats.trailingMarkers > 0 && nextTask.units === curUnits + stats.units && nextTask.markers > (stats.units > 0 ? 0 : curMarkers))
          ),
        );
        if (shouldDescend) {
          if (walkChildren(child.children, child.openEnd, revKey) < 0) return -1;
        } else if (stats.units > 0) {
          curUnits += stats.units;
          curMarkers = stats.trailingMarkers;
        } else {
          curMarkers += stats.trailingMarkers;
        }
        cursorPos = child.end;
        flushAt(cursorPos, currentRev);
        continue;
      }

      if (TRANSPARENT_INLINE_CONTAINERS.has(child.name)) {
        const stats = subtreeContentStats(xml, child);
        const nextTask = tasks[taskIdx];
        const innerTarget = child.name === 'w:sdt'
          ? child.children.find((grand) => grand.name === 'w:sdtContent')
          : child;
        const shouldDescend = Boolean(
          innerTarget && nextTask && (
            (stats.units > 0 && nextTask.units < curUnits + stats.units) ||
            (stats.trailingMarkers > 0 && nextTask.units === curUnits + stats.units && nextTask.markers > (stats.units > 0 ? 0 : curMarkers)) ||
            (nextTask.enclosingUndecidedRev !== undefined && xml.slice(child.start, child.end).includes('w:id='))
          ),
        );
        if (shouldDescend && innerTarget) {
          if (walkChildren(innerTarget.children, innerTarget.openEnd, currentRev) < 0) return -1;
        } else if (stats.units > 0) {
          curUnits += stats.units;
          curMarkers = stats.trailingMarkers;
        } else {
          curMarkers += stats.trailingMarkers;
        }
        cursorPos = child.end;
        flushAt(cursorPos, currentRev);
        continue;
      }

      // Other non-content inline markup (proofErr, bookmarkStart/End, etc.): pass without changing units/markers.
    }
    flushAt(cursorPos, currentRev);
    return cursorPos;
  };

  const pPr = paraSpan.children.find((child) => child.name === 'w:pPr');
  const startPos = pPr ? pPr.end : paraSpan.openEnd;
  if (walkChildren(paraSpan.children, startPos, undefined) < 0) return null;
  if (taskIdx !== tasks.length) return null;
  return edits;
}
