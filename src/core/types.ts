import type {
  CompareRefusalCode,
  CompareReport,
  OpenChangeRecord,
  OpenChangesPerSide,
  OpenChangesPolicy,
} from './compare-versions';

export type { CompareRefusalCode, CompareReport, OpenChangeRecord, OpenChangesPerSide, OpenChangesPolicy };

export interface CompareWorkspaceOptions {
  left: string;
  right: string;
  openChanges?: OpenChangesPolicy | OpenChangesPerSide;
  overwrite?: boolean;
}

export type CompareWorkspaceRefusalCode =
  | CompareRefusalCode
  | 'invalid_selection'
  | 'derived_file'
  | 'same_file'
  | 'file_not_found'
  | 'output_exists'
  | 'unsafe_output_path';

export type CompareWorkspaceResult =
  | {
      ok: true;
      leftFileName: string;
      rightFileName: string;
      outputFileName: string;
      outputPath: string;
      sizeBytes: number;
      downloadUrl: string;
      compareId: string;
      report: CompareReport;
    }
  | {
      ok: false;
      code: CompareWorkspaceRefusalCode;
      reason: string;
      outputFileName?: string;
      leftOpenChanges?: OpenChangeRecord[];
      rightOpenChanges?: OpenChangeRecord[];
      missingPreservedChanges?: OpenChangeRecord[];
    };

export type WorkMode = 'review' | 'draft';

export type ParagraphStyle = 'Normal' | 'Heading1' | 'Heading2' | 'ListParagraph';

export type CommentCategory = 'risk' | 'question' | 'drafting';

export type AuditCheckType = 'definitions' | 'cross_refs' | 'citations' | 'pre_send';

export type LegalAuditRuleId =
  | 'def_undefined'
  | 'def_unused'
  | 'def_variant'
  | 'xref_section'
  | 'xref_annex'
  | 'xref_unchecked'
  | 'xref_autonum'
  | 'citation'
  | 'placeholder'
  | 'emoji'
  | 'bidi_control'
  | 'zero_width'
  | 'confusable_pair'
  | 'typography_quotes'
  | 'typography_dash'
  | 'typography_double_space'
  | 'typography_orphans'
  | 'hyperlink_broken'
  | 'hyperlink_inactive'
  | 'plain_url';

export interface LegalAuditOptions {
  /** Opt-in: check missing non-breaking spaces after single-letter Polish conjunctions/prepositions (a, i, o, u, w, z). Off by default. */
  includeOrphanSpaces?: boolean;
  /** Additive: authors considered "own" (default ['Asystent']) for review-mode provenance checks. */
  ownAuthors?: readonly string[];
}

export type TypographyScope = 'new_changes_only' | 'full_clean_no_track_changes';

export type ExportMode = 'redline' | 'clean';

/**
 * Trop-aligned legal citation verification contract (PRD review pkt 5 / ADR 043).
 * Empty `checks` means nothing has been checked yet ("do sprawdzenia: nic nie sprawdzono").
 * "do sprawdzenia" clears automatically ONLY when `checks.length > 0` and every check
 * has the positive status for its kind: register → 'found', quotation → 'checked_found',
 * in_force → 'in_force'. Any other status, a missing status, or an unknown kind keeps the flag.
 * `words` is displayed verbatim.
 */
export type CitationKind = 'ruling' | 'act' | 'eu' | 'interpretation';

export type RegisterRegistry =
  | 'SAOS'
  | 'ELI'
  | 'SN'
  | 'CBOSA'
  | 'EUR-Lex'
  | 'EUREKA'
  | 'TK';

export type RegisterCheckStatus =
  | 'found'
  | 'not_found'
  | 'mismatch'
  | 'not_checkable'
  | 'not_checked';

export type QuotationCheckStatus = 'checked_found' | 'not_found' | 'not_checked';

export type InForceCheckStatus = 'in_force' | 'repealed' | 'unknown';

export type VerificationCheck =
  | {
      check: 'register';
      registry: RegisterRegistry;
      status: RegisterCheckStatus;
      reason?: string;
      url?: string;
      checked_at?: string;
    }
  | {
      check: 'quotation';
      status: QuotationCheckStatus;
      source_url?: string;
      source_sha256?: string;
    }
  | {
      check: 'in_force';
      status: InForceCheckStatus;
      as_of?: string;
    };

export interface CitationVerification {
  citation: {
    kind: CitationKind;
    text: string;
    normalized?: Record<string, string>;
  };
  checks: VerificationCheck[];
  /** Human-readable sentence owned strictly by the verifier (editor never rewrites it). */
  words: string;
  verifier?: {
    name: string;
    version: string;
  };
}

export interface RunText {
  text: string;
  runFormat?: { openXml: string; propertiesXml?: string };
  originalTextXml?: { text: string; xml: string; deleted: boolean };
}

export interface TextSegment extends RunText {
  id: string;
  type: 'text' | 'ins' | 'del';
  revisionRuns?: RunText[];
  /** Inline OOXML preserved verbatim when rendering a modified paragraph. */
  rawInlineXml?: string;
  rawInlineKind?: 'field' | 'hyperlink';
  inlineElementName?: string;
  /** QA R2 P1-5 (additive): true when the run carries active w:vanish / w:specVanish / w:webHidden formatting. */
  hidden?: boolean;
  /** R-AUD-PL (additive): resolved target URL or internal anchor for a hyperlink or HYPERLINK field. */
  hyperlinkTarget?: string;
  /** R-AUD-PL (additive): deterministic hyperlink issue detected from document.xml.rels / bookmarks / target format. */
  hyperlinkIssue?: 'missing_rel' | 'empty_target' | 'missing_anchor' | 'local_file' | 'invalid_url' | 'no_target';
  /** R-AUD-PL (additive): short factual detail for hyperlinkIssue (e.g. missing rId or bookmark name). */
  hyperlinkDetail?: string;
  commentRangeIds?: string[];
  ooxmlId?: string;
  rawRevisionXml?: string;
  moveRevision?: boolean;
  author?: string;
  date?: string;
  changeId?: string;
  reason?: string;
  legalBasis?: string[];
  needsVerification?: boolean;
  detectedCitations?: string[];
  verifications?: CitationVerification[];
}

export interface ParagraphBlock {
  kind: 'paragraph';
  anchorId: string;
  /** D17 (additive): permanent paragraph identifier (`pid_<8 uppercase hex>`) derived from `w14:paraId`. Omitted when the paragraph has no `w14:paraId`. */
  stableId?: string;
  style: ParagraphStyle;
  segments: TextSegment[];
  numberingLevelText?: string;
  numberingStart?: number;
  /** Original OOXML paragraph properties preserved for in-place patching */
  rawPPrXml?: string;
  rawParagraphOpenXml?: string;
  /** Reason why rewriting the paragraph from segments would be unsafe. */
  paragraphRewriteBlocker?: string;
  /** Fallback for models created before per-run formatting was recorded. */
  rawDefaultRPrXml?: string;
  /** True when the source OOXML paragraph uses Word automatic numbering (<w:numPr>) */
  hasAutoNumbering?: boolean;
  numId?: string;
  ilvl?: number;
  /** True when modified or inserted during the current session (controls in-place patching) */
  dirty?: boolean;
  isNewTrackedParagraph?: boolean;
  trackedAuthor?: string;
  trackedDate?: string;
  trackedChangeId?: string;
  reason?: string;
  legalBasis?: string[];
  needsVerification?: boolean;
  verifications?: CitationVerification[];
}

export interface TableCellBlock {
  anchorId: string;
  rowIndex: number;
  colIndex: number;
  isHeader?: boolean;
  paragraphs: ParagraphBlock[];
}

export interface TableRowBlock {
  rowIndex: number;
  cells: TableCellBlock[];
}

export interface TableBlock {
  kind: 'table';
  tableId: string;
  caption?: string;
  rows: TableRowBlock[];
}

export type DocumentBlock = ParagraphBlock | TableBlock;

export interface CommentReply {
  id: string;
  ooxmlId?: string;
  rawCommentXml?: string;
  author: string;
  initials: string;
  date: string;
  body: string;
  legalBasis?: string[];
  needsVerification?: boolean;
  detectedCitations?: string[];
  verifications?: CitationVerification[];
  /** R4h A (additive): see CommentThread. */
  stableId?: string;
  fingerprint?: string;
}

export interface CommentThread {
  id: string;
  ooxmlId?: string;
  rawCommentXml?: string;
  anchorId: string;
  /** R5b-6 (additive): the file has no range of this comment in the text (only a reference); no range is written for it. */
  noRangeInFile?: boolean;
  quote: string;
  author: string;
  initials: string;
  date: string;
  body: string;
  category: CommentCategory;
  resolved?: boolean;
  legalBasis?: string[];
  needsVerification?: boolean;
  detectedCitations?: string[];
  verifications?: CitationVerification[];
  /** R4g B5 (additive): the lawyer marked this comment internal; it stays out of the exports for the other side. Kept in the session file, not in the docx. */
  internal?: boolean;
  /** R4h A (additive): the identity of the comment the hub keeps across saves and renumbering; the export screen and the markers use it. */
  stableId?: string;
  /** R4h A (additive): SHA-256 of who wrote what in the thread; the export selection is bound to it. Only for comments of the assistant. */
  fingerprint?: string;
  replies: CommentReply[];
}

export function isChangeActionAvailable(
  change: Pick<TrackedChangeSummary, 'resolutionMessage' | 'unsupportedActions'>,
  action: 'accept' | 'reject',
): boolean {
  return !change.resolutionMessage && !change.unsupportedActions?.includes(action);
}

export function isCleanExportBlockedByChange(
  change: TrackedChangeSummary,
  lawyerAuthor: string,
  ownAuthors?: ReadonlySet<string>,
): boolean {
  const otherAuthor = ownAuthors
    ? !ownAuthors.has(change.author)
    : change.author !== 'Asystent' && change.author !== lawyerAuthor;
  return otherAuthor || Boolean(change.resolutionMessage && !change.canAcceptOnCleanExport);
}

export interface TrackedChangeSummary {
  changeId: string;
  anchorId: string;
  locationLabel: string;
  partName?: string;
  resolutionMessage?: string;
  unsupportedActions?: Array<'accept' | 'reject'>;
  /** The clean exporter can accept the change when its author is the lawyer or assistant. */
  canAcceptOnCleanExport?: boolean;
  kind: 'edit' | 'insert_paragraph' | 'delete';
  author: string;
  date: string;
  oldText: string;
  newText: string;
  reason: string;
  legalBasis: string[];
  needsVerification: boolean;
  detectedCitations: string[];
  verifications: CitationVerification[];
  /**
   * QA R4 P0 (additive): the lawyer approved this change of their own side (Asystent or the lawyer) in the window. It stays a
   * tracked change in the working copy, so `.klient.docx` shows it to the other side under the lawyer's name; the clean
   * export accepts it as before. Absent: not approved (an open proposal).
   */
  approved?: boolean;
  /** R4c: SHA-256 of the content of the change (the hub attaches it); the export confirmation is bound to it. */
  fingerprint?: string;
  /** Stage 3 #1a (additive): numeric OOXML w:id values in word/document.xml belonging to this change (e.g. [delId, insId] for a replacement). */
  revisionIds?: number[];
  /** Additive: technical companion changeIds (e.g. paragraph-mark `part:word/document.xml:w:ins:<id>` on the preceding paragraph) resolved atomically with this proposal. */
  companionChangeIds?: string[];
}

export interface DocumentMetadata {
  title: string;
  headerText: string;
  footerText: string;
  creator: string;
  lastModifiedBy: string;
  footnotes?: Array<{ id: string; author: string; text: string }>;
  endnotes?: Array<{ id: string; author: string; text: string }>;
}

export interface DocumentModel {
  docId: string;
  fileName: string;
  originalPath: string;
  workingPath: string;
  sessionPath: string;
  originalSha256: string;
  docRevision: number;
  mode: WorkMode;
  metadata: DocumentMetadata;
  blocks: DocumentBlock[];
  comments: CommentThread[];
  lastCheckpointAt: string | null;
  /** Tracks anchors modified/inserted so OOXML in-place patching touches ONLY dirty paragraphs */
  dirtyAnchors?: string[];
  /** True when comments were modified in session */
  commentsDirty?: boolean;
  /**
   * PR5 (additive): set only on a copy sent to a Folio window that asked for a slim model; `blocks` and `comments`
   * are then empty there (the hub's model is unchanged). Never set on the hub's own model.
   */
  blocksOmitted?: boolean;
}

export interface SnapshotAnchor {
  anchorId: string;
  /** D17 (additive): permanent paragraph identifier (`pid_<8 uppercase hex>`) derived from `w14:paraId`. Omitted when the paragraph has no `w14:paraId`. */
  stableId?: string;
  kind: 'paragraph' | 'table_cell';
  style: ParagraphStyle;
  locationLabel: string;
  visibleText: string;
  hasTrackedChanges: boolean;
  hasAutoNumbering?: boolean;
  /** QA R2 P1-5 (additive): true when this paragraph contains hidden text runs (w:vanish / w:specVanish / w:webHidden). */
  hasHiddenText?: boolean;
  tableId?: string;
  rowIndex?: number;
  colIndex?: number;
}

export interface DocumentSnapshot {
  docId: string;
  fileName: string;
  docRevision: number;
  mode: WorkMode;
  anchors: SnapshotAnchor[];
  trackedChanges: TrackedChangeSummary[];
  /** Blocks the redline (.klient.docx) export. */
  clientExportBlockers?: string[];
  /** R4: comments written by the assistant (with replies), the number the redline export screen shows and can leave out. */
  assistantComments?: number;
  /** R4: the revision the lists of blockers were computed for. Absent: the lists are not known for this revision and must be asked for. */
  exportInfoRevision?: number;
  /** R4: blockers of the redline export when the assistant comments stay in; present only when there are such comments. */
  clientExportBlockersWithComments?: string[];
  /** Blocks the clean (.final.docx) export; absent in older snapshots, then clientExportBlockers applies. */
  cleanExportBlockers?: string[];
  /**
   * R4g B4 (additive): hidden text (w:vanish, w:specVanish, w:webHidden set on the text) the package holds, with the
   * sentence the lists of blockers carry and the fingerprint the lawyer's decision is bound to. Absent: none found.
   */
  /** R4i (additive): marks "internal" whose comment is not in the file; they block the redline export until taken off. */
  lostInternalMarks?: Array<{ stableId: string; preview: string }>;
  /** R4h C (additive): paragraphs of headers, footers, footnotes and endnotes, with their part; read-only anchors. */
  storyAnchors?: Array<{ anchorId: string; partName: string; kind: 'header' | 'footer' | 'footnote' | 'endnote'; locationLabel: string; visibleText: string }>;
  hiddenText?: { places: number; locations: string[]; message: string; fingerprint: string; /** R4h: the start of each hidden text with its place. */ previews: string[] };
  /**
   * R4g D10 (additive): set when the package uses unusual namespace prefixes, so that identity checks of the export cannot be
   * trusted; the sentence is the one the export refuses with. Absent when the package is fine.
   */
  namespaceWarning?: string;
  /**
   * R-WC2 (additive): set when X.asystent.docx on disk differed from the sidecar's workingSha256 at load/reload;
   * changeReasons and verifications were re-paired by content fingerprint (failing closed to "do sprawdzenia").
   */
  externalWorkingCopyWarning?: ExternalWorkingCopyWarning;
  /**
   * R-WC5 (G4, additive): suspected default editor aliases (e.g. "WordCraft User", "Author") or likely variants
   * of the configured lawyer name found in tracked changes or comments that have not been confirmed yet. Absent when none.
   */
  authorAliasWarnings?: AuthorAliasWarning[];
  /**
   * R-WC5 (G4, additive): author aliases explicitly confirmed by the lawyer as their own for this document. Absent when empty.
   */
  confirmedAuthorAliases?: string[];
  /**
   * R-PDF-F (additive): fonts actually used in the document that are not among the bundled `@stll/folio-fonts`
   * families (or their metric-compatible equivalents), with `w:altName` and the bundled replacement family.
   * Present when non-empty so both the export modal and MCP agents can warn the lawyer before PDF export.
   */
  missingFonts?: PdfMissingFont[];
  /**
   * P3000 (additive): set only on a copy sent to a Folio window that asked for a slim snapshot (`X-Trop-Snapshot: slim`
   * or `slimSnapshot: true` in the WebSocket subscription); `anchors` is then empty there and `storyAnchors` absent
   * (the hub's snapshot and every MCP answer are unchanged). Never set on the hub's own snapshot.
   */
  anchorsOmitted?: boolean;
  /**
   * QA R4 (additive): on the same slim copy, the anchor ids in document order (no text), so that the window can name a
   * paragraph by its real place ("akapit 7") without the anchors themselves. Absent on full snapshots (read `anchors`).
   */
  anchorOrder?: string[];
  /**
   * Zadania dla Asystenta (additive): the lawyer's private task queue (1B) as reconciled views, including `done` ones.
   * Hub RAM + X.asystent.session.json only; never written to any .docx/.pdf. Kept on slim snapshots too (tiny). Absent when empty.
   */
  lawyerInstructions?: LawyerInstructionView[];
  /** Zadania dla Asystenta (additive): active push targets (`--wait-for-tasks` + Claude Code hook waiters + bound T3 thread). */
  assistantListenerCount?: number;
  /** Zadania dla Asystenta (additive): true when a local T3 Code thread is bound (`--bind-t3`). */
  t3ThreadBound?: boolean;
  /** Zadania dla Asystenta (additive): true while a Claude Code Stop hook (`--claude-stop-hook`) is armed on the Hub. */
  claudeHookConnected?: boolean;
  comments: CommentThread[];
}

export interface ProposeEditInput {
  docId: string;
  anchorId: string;
  oldText: string;
  newText: string;
  occurrence?: number;
  prefix?: string;
  suffix?: string;
  reason: string;
  legalBasis?: string[];
  verifications?: CitationVerification[];
  author?: string;
  /** Zadania dla Asystenta (additive): tasks of the lawyer (`lawyerInstructions[].id`) this proposal answers; linked fail-open after the commit. */
  instructionIds?: string[];
}

export interface ValidatedEditCommand {
  docId: string;
  anchorId: string;
  oldText: string;
  newText: string;
  matchStart: number;
  matchEnd: number;
  reason: string;
  legalBasis: string[];
  author: string;
  needsVerification: boolean;
  detectedCitations: string[];
  verifications: CitationVerification[];
}

export interface ProposeInsertParagraphInput {
  docId: string;
  afterAnchorId: string;
  text: string;
  style?: ParagraphStyle;
  reason: string;
  legalBasis?: string[];
  verifications?: CitationVerification[];
  author?: string;
  /**
   * QA R4 F3 (additive, optional): a piece of the text of the paragraph `afterAnchorId` names. Anchors follow the order of
   * the paragraphs, so after an insert the ones below it move by one; with `afterText` an insert aimed at a paragraph
   * that has moved is refused (re-run inspect_document) instead of landing in the wrong place.
   */
  afterText?: string;
  /** Zadania dla Asystenta (additive): see ProposeEditInput.instructionIds. */
  instructionIds?: string[];
}

export interface ValidatedInsertParagraphCommand {
  docId: string;
  afterAnchorId: string;
  text: string;
  style: ParagraphStyle;
  /** QA R4: false when the agent gave no style (then `style` is "Normal" and the neighbour's body style is kept). */
  styleGiven?: boolean;
  reason: string;
  legalBasis: string[];
  author: string;
  needsVerification: boolean;
  detectedCitations: string[];
  verifications: CitationVerification[];
}

export interface ProposeCommentInput {
  docId: string;
  anchorId: string;
  quote: string;
  body: string;
  replyToCommentId?: string;
  category?: CommentCategory;
  legalBasis?: string[];
  verifications?: CitationVerification[];
  author?: string;
  /** Zadania dla Asystenta (additive): see ProposeEditInput.instructionIds. */
  instructionIds?: string[];
}

export interface ValidatedCommentCommand {
  docId: string;
  anchorId: string;
  quote: string;
  body: string;
  replyToCommentId?: string;
  category: CommentCategory;
  legalBasis: string[];
  author: string;
  needsVerification: boolean;
  detectedCitations: string[];
  verifications: CitationVerification[];
}

export interface ApplyResult {
  status: 'applied' | 'rejected';
  reason?: string;
  changeId?: string;
  relatedChangeIds?: string[];
  commentId?: string;
  anchorId?: string;
  /** D17 (additive): permanent paragraph identifier (`pid_<8 uppercase hex>`) of `anchorId`, when present. */
  stableId?: string;
  docRevision?: number;
  needsVerification?: boolean;
  detectedCitations?: string[];
  verifications?: CitationVerification[];
  /** Zadania dla Asystenta (additive): the tasks of the lawyer this proposal was linked to. */
  linkedInstructionIds?: string[];
  /** Zadania dla Asystenta (additive): fail-open notes (e.g. an unknown task id); the proposal itself is never refused for them. */
  instructionWarnings?: string[];
}

export type ProposeBatchStepTool = 'propose_edit' | 'propose_comment' | 'propose_insert_paragraph';

export interface ProposeBatchStepInput {
  stepId: string;
  tool: ProposeBatchStepTool;
  args: Record<string, unknown>;
}

export interface ProposeBatchInput {
  docId: string;
  expectedDocRevision?: number;
  steps: ProposeBatchStepInput[];
}

export type ValidatedBatchStep =
  | {
      stepId: string;
      index: number;
      tool: 'propose_edit';
      command: ValidatedEditCommand;
    }
  | {
      stepId: string;
      index: number;
      tool: 'propose_insert_paragraph';
      command: ValidatedInsertParagraphCommand;
    }
  | {
      stepId: string;
      index: number;
      tool: 'propose_comment';
      command: ValidatedCommentCommand;
    };

export interface BatchStepResult {
  stepId: string;
  index: number;
  tool: string;
  status: 'applied' | 'rejected' | 'not_applied';
  changeId?: string;
  relatedChangeIds?: string[];
  commentId?: string;
  anchorId?: string;
  stableId?: string;
  needsVerification?: boolean;
  detectedCitations?: string[];
  verifications?: CitationVerification[];
  verificationDisplay?: string[];
  reason?: string;
  /** Zadania dla Asystenta (additive): see ApplyResult.linkedInstructionIds. */
  linkedInstructionIds?: string[];
  /** Zadania dla Asystenta (additive): see ApplyResult.instructionWarnings. */
  instructionWarnings?: string[];
}

export interface ProposeBatchResult {
  status: 'applied' | 'rejected';
  docRevision: number;
  reason?: string;
  steps: BatchStepResult[];
}

/**
 * Lawyer decision log entry (equivalent to Trop's dziennik.jsonl) persisted in .session.json.
 */
export interface LawyerDecisionRecord {
  id: string;
  timestamp: string;
  decidedBy: string;
  action: 'accept' | 'reject' | 'accept_all_by_author' | 'reject_all_by_author';
  targetAuthor: string;
  count: number;
  changeIds: string[];
  /**
   * R4g D7 (Trop contract, additive): `clean_export` marks an entry written by the clean export (a change accepted there,
   * not by a single decision of the lawyer). QA R4 P0 (additive): `tracked_for_client` marks an `accept` of the lawyer's own
   * side that was approved but kept as a tracked change (it reaches `.klient.docx` under the lawyer's name). Absent on every
   * other entry. No new `action` value.
   */
  context?: 'clean_export' | 'tracked_for_client';
}

export interface SessionLogEntry {
  id: string;
  timestamp: string;
  tool: string;
  status: 'applied' | 'rejected';
  anchorId?: string;
  summary: string;
  reason?: string;
  legalBasis?: string[];
  needsVerification?: boolean;
  detectedCitations?: string[];
  verifications?: CitationVerification[];
  decision?: LawyerDecisionRecord;
}

export interface LegalAuditFinding {
  id: string;
  category: AuditCheckType;
  severity: 'error' | 'warning' | 'info';
  title: string;
  description: string;
  /** R-AUD-PL (additive): short Polish explanation of why this finding matters before sending. */
  why?: string;
  /** R-AUD-PL (additive): deterministic rule identifier for audit checks. */
  ruleId?: LegalAuditRuleId;
  anchorId: string;
  /** Additive (D17): permanent paragraph stableId when available. */
  stableId?: string;
  /** Additive: stable content-derived fingerprint for deduplication and future sidecar joins. */
  fingerprint?: string;
  locationLabel: string;
  excerpt: string;
  needsVerification?: boolean;
  verification?: CitationVerification;
  /** Additive: distinguishes pre-existing body citations from citations introduced in tracked insertions/comments. */
  citationOrigin?: 'body' | 'insertion' | 'comment';
  /** Additive: occurrence count across the document for frequency-aware rules. */
  occurrences?: number;
  isAutoNumberedUnchecked?: boolean;
}

export interface CrossRefAuditSummary {
  totalReferencesFound: number;
  checkedReferences: number;
  brokenReferences: number;
  uncheckedReferences: number;
  uncheckedAutoNumberedCount: number;
  /** Factual ADR-043 sentence stating exactly what code checked and skipped with named units */
  summarySentence: string;
}

export interface LegalAuditReport {
  docId: string;
  docRevision: number;
  generatedAt: string;
  checksRun: AuditCheckType[];
  /** Additive: set when the document is not in Polish; the checks written for Polish were then not run. */
  documentLanguage?: 'other';
  /** Additive: WorkMode under which this audit was evaluated ('review' | 'draft'). */
  mode?: WorkMode;
  /** Additive: true when the report was produced with the opt-in orphan-space (twarde spacje) check. */
  includeOrphanSpaces?: boolean;
  crossRefSummary: CrossRefAuditSummary;
  summary: {
    total: number;
    definitions: number;
    crossRefs: number;
    citations: number;
    /** R-AUD-PL (additive): number of findings in the `pre_send` category. */
    preSend?: number;
    openVerificationFlags: number;
    /** Additive: severity counts and actionable total (`errors + warnings`). */
    errors?: number;
    warnings?: number;
    info?: number;
    actionable?: number;
    /** Additive: count of counterparty-text typography findings suppressed in `review` mode. */
    reviewSuppressed?: number;
  };
  findings: LegalAuditFinding[];
}

export interface WorkspaceFileSummary {
  fileName: string;
  relativePath: string;
  sizeBytes: number;
  hasWorkingCopy: boolean;
  modifiedAt: string;
}

/** R6 (additive): read-only `.redline.docx` file listed separately from editable original `.docx` files. */
export interface RedlineFileSummary {
  fileName: string;
  relativePath: string;
  sizeBytes: number;
  modifiedAt: string;
}

/** R6 (additive): read-only preview payload for a `.redline.docx` comparison file (never opens an editable session). */
export interface RedlinePreviewData {
  fileName: string;
  relativePath: string;
  sizeBytes: number;
  modifiedAt: string;
  downloadUrl: string;
  bytesUrl: string;
  trackedChanges: TrackedChangeSummary[];
  comments: CommentThread[];
  paraIds: Record<string, string>;
}

export type LeakPositionClass = 'author' | 'style' | 'text' | 'metadata' | 'tool';

export interface LeakEntry {
  file: string;
  pattern: string;
  addedOccurrences: number;
  forbiddenOccurrences: number;
  positionClass: LeakPositionClass;
  exportCount: number;
  originalCount: number;
}

export interface ZipLeakAudit {
  passed: boolean;
  scannedFiles: number;
  /** What blocks the export: identity (author, initials, userId), metadata and traces of the tool. */
  leaks: LeakEntry[];
  /**
   * R4 (owner decision 5): words in the text and in style names that match a pattern are reported, never blocking.
   * Additive: readers that do not know the field ignore it.
   */
  reported?: LeakEntry[];
}

/** What the lawyer chooses on the export screen; the hub honours it (KOM-05, DEC-04). */
export interface ExportOptions {
  /**
   * Redline only. `exclude` (the default when absent): the assistant's comments are internal and stay out of the file.
   * `include`: they go to the other side under the lawyer's name.
   */
  assistantComments?: 'include' | 'exclude';
  /**
   * Redline only (R4g D6, additive): the threads of the assistant that go to the other side, by the id the window shows
   * (`CommentThread.id`). Every other thread of the assistant stays out, as a whole with all its replies (D9). Excludes
   * `assistantComments`. Absent: none goes.
   */
  includeAssistantCommentIds?: string[];
  /** R4h A (additive): the fingerprint (`CommentThread.fingerprint`) of every thread in `includeAssistantCommentIds`, as the screen showed it. Required with them. */
  includeAssistantCommentFingerprints?: Record<string, string>;
  /**
   * Both exports (R4g B4, additive): what to do with hidden text. Without it an export of a document that has hidden text
   * is refused. `fingerprint` is the one of `DocumentSnapshot.hiddenText` the lawyer saw; another text makes the decision void.
   */
  hiddenText?: { action: 'remove' | 'keep'; fingerprint: string };
  /** Clean only. The explicit confirmation of accepting the assistant's changes that still carry a verification flag. */
  confirmFlaggedAcceptance?: boolean;
  /**
   * Clean only. What the lawyer confirmed: exactly these flagged changes (sorted change ids) in this revision of the
   * document. The hub refuses when the document now has other flagged changes or another revision.
   */
  confirmedChangeIds?: string[];
  confirmedDocRevision?: number;
  /** Clean only (R4c): the fingerprint of the content of each confirmed change, as the export screen showed it. */
  confirmedFingerprints?: Record<string, string>;
  /** R-WC4 (additive): explicit confirmation to overwrite an existing .klient.docx / .final.docx that changed outside this hub session. */
  overwrite?: boolean;
}

/** Every field of ExportOptions, for routes that pass the export screen's choices through (checked at compile time). */
export const EXPORT_OPTION_KEYS = [
  'assistantComments',
  'includeAssistantCommentIds',
  'includeAssistantCommentFingerprints',
  'hiddenText',
  'confirmFlaggedAcceptance',
  'confirmedChangeIds',
  'confirmedDocRevision',
  'confirmedFingerprints',
  'overwrite',
] as const satisfies readonly (keyof ExportOptions)[];
type MissingExportOptionKey = Exclude<keyof ExportOptions, (typeof EXPORT_OPTION_KEYS)[number]>;
/** Fails to compile when ExportOptions gains a field that EXPORT_OPTION_KEYS does not list. */
export const EXPORT_OPTION_KEYS_COMPLETE: [MissingExportOptionKey] extends [never] ? true : never = true;

export interface ExportResult {
  mode: ExportMode;
  outputFileName: string;
  outputPath: string;
  authorMappedFrom: string;
  authorMappedTo: string;
  exportDateMinute: string;
  authorRemappedCount: number;
  revisionDateUpdatedCount: number;
  rsidStrippedCount: number;
  originalSha256: string;
  originalIntact: boolean;
  assistantLeakCount: number;
  leakAudit: ZipLeakAudit;
  sizeBytes: number;
  downloadUrl: string;
  /** R4k (additive): the id of this export (sha256 of the file); the link serves only this export and answers 410 once it is replaced. */
  exportId?: string;
  /** Redline: comments of the assistant that were left out / that went out. Absent in older results. */
  assistantCommentsExcluded?: number;
  assistantCommentsIncluded?: number;
  /** Redline (R4g, additive): comments of other authors that left the file (replies in a thread of the assistant, comments marked internal). */
  otherCommentsExcluded?: number;
  /** Both (R4g B4): what the lawyer decided about hidden text and how many places it covered. Absent when the document had none. */
  hiddenText?: { action: 'remove' | 'keep'; places: number; /** R4h: places with hidden text in the file that went out (checked again in the final file). */ remaining: number };
  /** Clean: changes with an open verification flag that the lawyer confirmed accepting. */
  flaggedChangesAccepted?: number;
  /** Attributes, declarations and elements of the editing tool taken out of the file. */
  folioMarkupRemovedCount?: number;
}

/** R6c-B / R6c-C: bound confirmation token returned on 409 PDF warnings and sent back to confirm that exact warning set, document, revision, and clean bytes hash. */
export interface PdfWarningConfirmation {
  fingerprint: string;
  docRevision: number;
  docId: string;
  cleanContentSha256: string;
}

/** R6c / R6c-B: options for clean PDF export (POST /api/export-pdf). Additive to ExportOptions. */
export interface ExportPdfOptions extends ExportOptions {
  overwrite?: boolean;
  /** Bound confirmation token received from a previous 409 warning response for this document revision. */
  warningConfirmation?: PdfWarningConfirmation;
}

export interface PdfUnencodableChar {
  codePoint: number;
  hex: string;
  display: string;
  family: string;
  weight: number;
  italic: boolean;
}

export interface PdfUnsupportedItem {
  construct: string;
  pageIndex: number;
  detail: string;
}

/** R-PDF-F (additive): a font used in the document that will be substituted during PDF export. */
export interface PdfMissingFont {
  /** Font family requested by the document (runs, styles, or theme). */
  requested: string;
  /** OOXML `<w:altName>` declared in `word/fontTable.xml`, when present. */
  altName?: string;
  /** Bundled `@stll/folio-fonts` family embedded in the PDF in place of `requested`. */
  substitutedWith: string;
  /** Document parts where the font is used (e.g. `document`, `header`, `footer`, `footnote`, `endnote`). */
  sources?: string[];
}

export type ExportPdfRefusalCode =
  | 'invalid_request'
  | 'document_not_found'
  | 'clean_export_blocked'
  | 'unsafe_output_path'
  | 'output_exists'
  | 'external_change'
  | 'incomplete_text'
  | 'glyph_warnings'
  | 'layout_warnings'
  | 'font_warnings'
  | 'export_warnings'
  | 'stale_warning_confirmation'
  | 'pdf_engine_failed';

/** R-WC1 / R-WC3 (additive): structured report of an external change to X.docx or X.asystent.docx on disk. */
export interface ExternalChangeNotice {
  fileName: string;
  role: 'oryginał' | 'kopia robocza';
  /** `unreadable` (additive): the file is on disk but cannot be read, so a change cannot be ruled out. */
  change: 'created' | 'removed' | 'changed' | 'unreadable';
  message: string;
  /** R-WC3 (additive): SHA-256 of the file currently on disk (`null` when removed). */
  diskSha256?: string | null;
  /** R-WC3 (additive): ISO-8601 timestamp when the hub observed this external change. */
  detectedAt?: string;
}

/** R-WC3 (additive): result of saving the live session as a new standalone .docx copy without touching disk files. */
export interface SaveCopyResult {
  ok: true;
  fileName: string;
  relativePath: string;
  outputPath: string;
  sizeBytes: number;
  sha256: string;
}

/** R-WC2 (additive): structured warning when X.asystent.docx on disk differs from sidecar workingSha256 on load/reload. */
export interface ExternalWorkingCopyWarning {
  fileName: string;
  expectedSha256: string;
  actualSha256: string;
  repairedCount: number;
  ambiguousCount: number;
  unmatchedCount: number;
  /** Change IDs marked "do sprawdzenia" because metadata could not be matched unambiguously. */
  flaggedChangeIds: string[];
  message: string;
}

export type AuthorAliasKind = 'default_alias' | 'name_variant';

/** R-WC5 (G4, additive): suspected alias of the lawyer's own author name found in tracked changes or comments. */
export interface AuthorAliasWarning {
  alias: string;
  kind: AuthorAliasKind;
  trackedChangesCount: number;
  commentsCount: number;
  message: string;
}

export type ExportPdfResult =
  | {
      ok: true;
      outputFileName: string;
      outputPath: string;
      sizeBytes: number;
      pageCount: number;
      downloadUrl: string;
      exportId: string;
      originalSha256: string;
      originalIntact: boolean;
      warnings: string[];
      unencodable: PdfUnencodableChar[];
      unsupported: PdfUnsupportedItem[];
      overlapPages: number[];
      /** R-PDF-F (additive): fonts used in the document that were substituted during PDF export. */
      missingFonts?: PdfMissingFont[];
    }
  | {
      ok: false;
      code: ExportPdfRefusalCode;
      reason: string;
      outputFileName?: string;
      warnings?: string[];
      glyphWarning?: string;
      layoutWarning?: string;
      /** R-PDF-F (additive): Polish warning sentence when missing/substituted fonts were detected. */
      fontWarning?: string;
      /** Bound confirmation token (warning-set SHA-256 + docRevision) required to confirm these warnings. */
      warningConfirmation?: PdfWarningConfirmation;
      requiresGlyphConfirmation?: boolean;
      requiresLayoutConfirmation?: boolean;
      requiresFontConfirmation?: boolean;
      missingParagraphCount?: number;
      missingParagraphQuotes?: string[];
      unencodable?: PdfUnencodableChar[];
      unsupported?: PdfUnsupportedItem[];
      overlapPages?: number[];
      /** R-PDF-F (additive): fonts used in the document that will be substituted during PDF export. */
      missingFonts?: PdfMissingFont[];
    };


// ---------------------------------------------------------------------------------------------------------------------
// Zadania dla Asystenta (lawyer -> assistant working instructions). Private: Hub RAM and X.asystent.session.json only.
// They are NOT Word comments and are never written to any .docx, .pdf or session-log summary.
// ---------------------------------------------------------------------------------------------------------------------

/** 1A (Hub RAM only, never persisted): the passage the lawyer currently has selected (or the paragraph of the caret). */
export interface ActiveSelection {
  kind: 'range' | 'caret';
  /** `pid_<8 HEX>` of the body/table paragraphs touched (1..50), in document order. */
  stableIds: string[];
  /** Visible text of the selection (<= 1000 chars); empty for a caret. */
  quote: string;
  quoteTruncated?: boolean;
  prefix?: string;
  suffix?: string;
  docRevision: number;
  windowHasUnsavedEdits?: boolean;
  capturedAt: string;
}

/** What `inspect_document` returns as `lawyerSelection`. */
export interface ActiveSelectionView extends ActiveSelection {
  anchorId?: string;
  locationLabel?: string;
  ageSeconds: number;
  stale: boolean;
}

export type LawyerInstructionAnchorState = 'ok' | 'text_changed' | 'missing';
export type LawyerInstructionStatus = 'open' | 'proposed' | 'done';

export interface LawyerInstructionLink {
  kind: 'change' | 'comment';
  id: string;
  at: string;
  docRevision: number;
  /** Updated on resolveChange: accepted proposals complete the task, rejected ones return it to `open`. */
  outcome?: 'pending' | 'accepted' | 'rejected';
}

/** 1B (persisted ONLY in X.asystent.session.json). */
export interface LawyerInstruction {
  id: string;
  seq: number;
  instruction: string;
  anchor: { stableIds: string[]; quote: string; prefix?: string; suffix?: string; textHash?: string };
  locationLabelAtPin: string;
  docRevisionAtPin: number;
  createdAt: string;
  updatedAt: string;
  doneAt?: string;
  links?: LawyerInstructionLink[];
}

export interface LawyerInstructionView {
  id: string;
  seq: number;
  instruction: string;
  status: LawyerInstructionStatus;
  stableIds: string[];
  anchorId?: string;
  locationLabel: string;
  quote: string;
  prefix?: string;
  suffix?: string;
  anchorState: LawyerInstructionAnchorState;
  mergedIntoStableId?: string;
  createdAt: string;
  updatedAt: string;
  linkedChangeIds?: string[];
  linkedCommentIds?: string[];
}

/**
 * RAM-only live dispatch payload sent when the lawyer triggers "Wyślij do Asystenta" (manual batch or auto-send).
 * Delivered to any attached `tropword --wait-for-tasks` watcher so an idle AI session wakes up automatically.
 */
export interface TaskDispatchEvent {
  dispatchSeq: number;
  docId: string;
  fileName: string;
  docRevision: number;
  dispatchedAt: string;
  mode: 'manual' | 'auto';
  tasks: LawyerInstructionView[];
  selection?: ActiveSelectionView;
}
