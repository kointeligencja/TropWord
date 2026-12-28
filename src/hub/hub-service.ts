import { isPolishDocument } from '../core/document-language';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { assertSafeDocxZipSize, assertWellFormedDocxXml } from './docx-validation';
import { equalBytes } from '../core/bytes';
import { isChangeActionAvailable, isCleanExportBlockedByChange } from '../core/types';
import type {
  ApplyResult,
  AuditCheckType,
  BatchStepResult,
  CitationVerification,
  CommentThread,
  CompareWorkspaceOptions,
  CompareWorkspaceResult,
  DocumentModel,
  DocumentSnapshot,
  TrackedChangeSummary,
  ExportMode,
  ExportOptions,
  ExportPdfOptions,
  ExportPdfResult,
  ExportResult,
  ExternalChangeNotice,
  ExternalWorkingCopyWarning,
  LawyerDecisionRecord,
  LawyerInstructionView,
  LegalAuditReport,
  OpenChangesPerSide,
  OpenChangesPolicy,
  ParagraphBlock,
  PdfMissingFont,
  ProposeBatchResult,
  ProposeBatchStepTool,
  ProposeCommentInput,
  ProposeEditInput,
  ProposeInsertParagraphInput,
  RedlineFileSummary,
  RedlinePreviewData,
  SaveCopyResult,
  SessionLogEntry,
  TypographyScope,
  ValidatedBatchStep,
  WorkMode,
  WorkspaceFileSummary,
  ZipLeakAudit,
} from '../core/types';
import {
  collectForeignElements,
  describeForeignInvariantViolation,
  type OperationEdit,
  ForeignInvariantError,
  readForeignPackageParts,
  retainedCommentsAfterTextRemoval,
  type RetainedCommentNotice,
  TYPOGRAPHY_SUBSTITUTIONS,
} from '../core/foreign-invariant';
import {
  findParagraphByAnchor,
  findXmlIllegalCharacter,
  getNormalizedParagraphText,
  validateInsertParagraph,
  validateLawyerAuthorName,
  validateProposeComment,
  validateProposeEdit,
} from '../core/anchor-validator';
import { normalizeDuplicateRevisions } from '../core/noop-revisions';
import { FOLIO_STORY_RESOLUTION_MESSAGE, FolioEngineSession } from '../core/folio-engine-session';
import type { EngineOpenMeta, EngineSession, ForeignChangeKey, SessionMetadata, VerifiedBytes } from '../core/engine-session';
import { exportBytesForClient, roundDateToMinuteIso } from '../core/export-layer';
import { listFormattingRevisions } from '../core/format-revisions';
import { commentIdentityRefusal, protectedCommentsRefusal } from './editor-comment-identity';
import { findStoryAnchorByParaId, listStoryAnchors, storyAnchorRefusal } from '../core/story-anchors';
import { parseDocxBuffer } from '../core/docx-model';
import {
  advanceParagraphIdLedger,
  carryForwardLedgerOnEpochBump,
  createInitialLedger,
  extractParagraphEntries,
  malformedStableIdMessage,
  mergeParagraphIdLedgers,
  parsePersistedLedger,
  parseStableParaIdInput,
  resolveStableId,
  sanitizeParagraphIdLedger,
  type ParagraphIdLedger,
  type ParagraphLedgerEntry,
} from '../core/stable-para-ids';
import { findHiddenText, hiddenTextFingerprint, hiddenTextMessage, hiddenTextPlaces, hiddenTextPreviews, hiddenTextStaleMessage, removeHiddenText } from '../core/hidden-text';
import { detectMissingPdfFonts } from '../core/pdf-fonts';
import { countAssistantComments, excludeAssistantComments, listAssistantThreads, listCommentRecords } from '../core/assistant-comments';
import { polishCount } from '../core/polish';
import { anchorIdsInSnapshotOrder, humanizeLawyerMessage } from './lawyer-place';
import { assistantExportNameMessage, isAssistantName, normaliseAuthorName } from '../core/author-name';
import { buildCleanExportAliasHint, detectAuthorAliasWarnings } from '../core/author-aliases';

import {
  buildInitialVerifications,
  countOpenVerificationFlags,
  DEFAULT_AUDIT_CHECKS,
  formatVerificationDisplay,
  hasOpenVerificationFlag,
  isVerificationOpen,
  normalizeCitationVerifications,
  runLegalAudit,
} from '../core/legal-audit';
import { flaggedChangeIds } from '../core/export-gate';
import { changeFingerprint } from './change-fingerprint';
import {
  buildChangeFingerprints,
  repairChangeReasonsOnExternalEdit,
  type ChangeContentFingerprint,
} from './sidecar-repair';
import { assertCanonicalNamespaces, namespaceBindingWarning } from '../core/namespace-check';
import { derivedArtifactEnding, isDerivedArtifactName, sanitizeUploadFileName } from './file-names';
import {
  COMPARE_WORKER_SHUTDOWN_MESSAGE,
  runCompareInWorker,
  terminateCompareWorker,
} from './compare-runner';
import {
  PDF_WORKER_SHUTDOWN_MESSAGE,
  runPdfExportInWorker,
  terminatePdfWorker,
} from './pdf-runner';
import { withParaIds } from '../core/para-ids';
import { inheritNewRunFormatting } from '../core/inherit-run-format';
import { withHeadingStyles } from '../core/heading-styles';
import { ambiguousSplitMessage, analyzeIdentity, changeIdentities, firstUntrackedDifference, type SplitChange } from './editor-save-identity';
import {
  EDITOR_SAVE_PREFIX,
  agentTargetAnchors,
  agentTargetParagraphs,
  agentTargetParagraphsByStep,
  anchorsForParaIds,
  paraIdsByAnchor,
  anchorsOverlap,
  describeEditorSaveRefusal,
  caretParagraphMessage,
  editingFragmentMessage,
  externalChange,
  externalChangeMessage,
  type ExternalChangeOperation,
  removedPackageParts,
  removedPartsMessage,
  staleRevisionMessage,
  stampFile,
  type EditorFlushAck,
  type EditorFlushGate,
  type FileStamp,
  UNKNOWN_EDITING_MESSAGE,
  untrackedEditMessage,
} from './editor-sync';


import {
  DocumentNotFoundError,
  ExportLinkGoneError,
  ExportOutputExistsError,
  ExternalChangeError,
  RedlinePreviewNotFoundError,
  ReloadConfirmationRequiredError,
} from './hub-errors';
import type { CommentIdentity, EditorFlushGuard, ExportInfo, HubEvent, InternalCommentMark, PersistedSessionSidecar, PreparedExport } from './hub-types';
import { hashCleanDocxPackage, lawyerWriteError, readSessionSidecar, unreadableFile, writeFileAtomicSync } from './hub-files';
import {
  PDF_HUB_SENTENCES,
  authorIllegalCharacterMessage,
  confirmationWithoutFingerprintsMessage,
  confirmationWithoutIdsMessage,
  describeLeak,
  flaggedAcceptanceMessage,
  flaggedConfirmationStaleMessage,
  flaggedContentChangedMessage,
  hiddenTextLogSentence,
  internalMarkLostMessage,
  modelTokens,
  threadChangedMessage,
  threadFingerprintsMissingMessage,
  validateExportOptions,
} from './export-messages';
import type { HubHost } from './service/hub-host';
import { ExternalWatch } from './service/external-watch';
import { CompareService } from './service/compare-service';
import { LAWYER_INSTRUCTIONS_NOTE } from '../core/lawyer-tasks';
import {
  LawyerTaskConflictError,
  LawyerTaskNotFoundError,
  LawyerTasksStore,
  LawyerTaskValidationError,
} from './lawyer-tasks-store';
import { T3ThreadBridge, type T3SendRunner, type T3ThreadTarget } from './t3-thread-bridge';

export {
  LawyerTaskConflictError,
  LawyerTaskNotFoundError,
  LawyerTaskValidationError,
};

export {
  DocumentNotFoundError,
  ExportLinkGoneError,
  ExportOutputExistsError,
  ExternalChangeError,
  RedlinePreviewNotFoundError,
  ReloadConfirmationRequiredError,
  PDF_HUB_SENTENCES,
  authorIllegalCharacterMessage,
  describeLeak,
  writeFileAtomicSync,
};
export type { HubEvent };

/**
 * R2f (item 3): the place and length change of an untracked edit, counted like the guard counts a marker's offset —
 * visible characters apart from tabs and breaks (a tab or a line break in the new text becomes w:tab / w:br).
 */
function editOf(anchorId: string, start: number, end: number, newText: string): OperationEdit {
  const oneCharDelta = (newText.match(/[\t\n]/g) ?? []).length;
  return { anchorId, start, end, delta: newText.length - oneCharDelta - (end - start), oneCharDelta };
}

/** The changeIds among `ids` that carry this w:id (folio: chg_<w:id>; the old engine: chg_<hash>_<w:id>). */
const idsForWid = (ids: readonly string[], wid: string | undefined) =>
  wid === undefined ? [] : ids.filter((id) => id === `chg_${wid}` || id.endsWith(`_${wid}`));

type ListedChange = { changeId: string; author: string; newText: string };

/** What the fallback of a bulk decision has settled so far: the change ids saved, and the last refusal sentence. */
interface GroupProgress {
  committedIds: string[];
  lastRefusal: string | null;
}

/** Foreign-element keys per listed change, and the keys of the paragraph marks with a change of their own (see decisionKeys). */
interface ForeignKeyIndex {
  byChange: Map<string, ForeignChangeKey[]>;
  markKeys: ForeignChangeKey[];
}

/**
 * R3l: the metadata of each split change, for the changeIds of its parts; null when it is not unique (the save is then
 * refused: the verification flag is never lost by a guess). The split change is found by its w:id (folio keeps it);
 * otherwise (the old engine's changeIds are not w:ids; a replacement is listed under one changeId) by being the only
 * change of that author with that inserted text whose changeId is gone after the save, or else the only one at all.
 */
export function carrySplitMetadata<M>(
  splits: readonly SplitChange[],
  before: readonly ListedChange[],
  after: readonly ListedChange[],
  meta: Readonly<Record<string, M>>,
): Record<string, M> | null {
  const out: Record<string, M> = {};
  const beforeIds = before.map((change) => change.changeId);
  const afterIds = new Set(after.map((change) => change.changeId));
  for (const split of splits) {
    const originalIds = idsForWid(beforeIds, split.originalId);
    let sources = originalIds.filter((id) => meta[id] !== undefined);
    if (originalIds.length === 0) {
      // R3m-4: found by text, the split change must be the only candidate. When several changes of that author have
      // that text and any of them carries metadata, which one was split is unknown: refuse rather than give one
      // change another's reason (an imported change without a reason next to a proposal with the same text).
      const text = split.partTexts.join('');
      // Whether a candidate is still listed after the save says nothing: a replacement stays listed under its
      // deletion's changeId, and the old engine renumbers untouched changes.
      const candidates = before.filter((change) => change.author === split.author && change.newText === text);
      sources = candidates.map((change) => change.changeId).filter((id) => meta[id] !== undefined);
      if (candidates.length > 1 && sources.length > 0) return null;
    }
    if (sources.length > 1) return null;
    if (sources.length === 0) continue; // a change without metadata (e.g. from an imported file): nothing to keep
    const data = meta[sources[0]];
    const parts: string[] = [];
    for (const wid of split.partIds) {
      const targets = idsForWid([...afterIds], wid);
      if (targets.length > 1) return null;
      if (targets.length === 1) parts.push(targets[0]);
    }
    // R3l item 4: the proposal's decision record names its revisions (kind and text) and changes; the split insertion
    // is now its parts, so the record says so, and every change of the proposal carries the same record (a part can
    // be accepted or rejected, with the rest of the proposal, against what was recorded).
    const record = data as M & { proposalRevisions?: Array<{ kind: string; text: string }>; proposalChangeIds?: string[] };
    let updated: M = data;
    if (record && typeof record === 'object' && (record.proposalRevisions || record.proposalChangeIds)) {
      const whole = split.partTexts.join('');
      const revisions = [...(record.proposalRevisions ?? [])];
      const at = revisions.findIndex((revision) => revision.kind === 'insertion' && revision.text === whole);
      if (at !== -1) revisions.splice(at, 1, ...split.partTexts.map((text) => ({ kind: 'insertion', text })));
      updated = {
        ...record,
        ...(record.proposalRevisions ? { proposalRevisions: revisions } : {}),
        ...(record.proposalChangeIds ? { proposalChangeIds: [...new Set([...record.proposalChangeIds, ...parts])] } : {}),
      };
      for (const id of [sources[0], ...(record.proposalChangeIds ?? [])]) if (afterIds.has(id)) out[id] = updated;
    }
    for (const id of parts) out[id] = updated;
  }
  return out;
}


export class LexDocxHubService {
  readonly workspaceDir: string;
  readonly realWorkspaceDir: string;
  defaultAuthor: string;
  private authorConfigured: boolean;
  /** QA R3 P1: docs edited by the lawyer while unconfigured (under placeholder "Prawnik"), so remembering the real name adopts that alias instead of treating it as a foreign author. */
  private readonly placeholderEditedDocs = new Set<string>();
  private readonly onRememberAuthor?: (author: string) => void;
  private sessions = new Map<string, EngineSession>();
  /** EKS-08: the trial export behind the lists of blockers, kept for the revision it was made for. */
  private exportInfoCache = new WeakMap<
    EngineSession,
    {
      revision: number;
      info: ExportInfo;
      prepared?: Partial<Record<ExportMode, {
        sourceBytes: Uint8Array;
        originalBytes: Buffer | undefined;
        targetAuthor: string;
        minute: string;
        ownKey: string;
        aliasesKey: string;
        internalKey: string;
        hasHiddenText: boolean;
        prepared: PreparedExport;
      }>>;
    }
  >();
  /** R3l: per document, the revision made by the last window save and the SHA-256 of the bytes the window sent. */
  private savedFrom = new Map<string, { revision: number; sha256: string }>();
  private originalBytes = new Map<string, Buffer>();
  private audits = new Map<string, LegalAuditReport>();
  /** PR4: identity of this hub process; a client seeing a new epoch must not compare stateSeq with the old one. */
  readonly hubEpoch: string = crypto.randomUUID();
  /** PR4: per document, the monotonic sequence number of the last `doc:state` emitted. */
  private stateSeq = new Map<string, number>();
  /** PR4: the stateSeq stamped when a snapshot object was emitted (HTTP responses reuse it). */
  private snapshotSeq = new WeakMap<DocumentSnapshot, number>();
  /** Memo key of the report in `audits`: same model/blocks/comments, docRevision, open flags, checks and options => same report. */
  private auditMemo = new Map<string, {
    model: DocumentModel;
    blocks: DocumentModel['blocks'];
    comments: DocumentModel['comments'];
    docRevision: number;
    flags: number;
    key: string;
    report: LegalAuditReport;
  }>();
  private logs = new Map<string, SessionLogEntry[]>();
  private decisions = new Map<string, LawyerDecisionRecord[]>();
  private internalComments = new Map<string, InternalCommentMark[]>();
  /** R4k: the export that the download link of a document and mode points to: its id (sha256 of the file) and the revision it was made for. */
  private latestExports = new Map<string, { exportId: string; sha256: string; docRevision: number }>();
  /** R6c-B: tracks the clean-export decision signature (docRevision + accepted changeIds) already logged per docId so .final.pdf does not duplicate decisions already logged by .final.docx. */
  private loggedCleanDecisionKey = new Map<string, string>();
  private exportSequence = 0;
  private closed = false;
  private identities = new Map<string, CommentIdentity[]>();
  private foundIdentities = new Map<string, Set<string>>();
  /** R4g D10: the namespace sentence per document, read when the document was opened (the file the window works on keeps its prefixes). */
  private namespaceWarnings = new Map<string, string>();
  /** R-WC2: SHA-256 of X.asystent.docx last written by the hub (or matched on open), persisted into X.asystent.session.json. */
  private workingSidecarSha256 = new Map<string, string>();
  /** R-WC2: Polish warning surfaced when X.asystent.docx differed from sidecar workingSha256 on load/reload. */
  private externalWorkingCopyWarnings = new Map<string, ExternalWorkingCopyWarning>();
  /** R-WC5 (G4): per-document author aliases explicitly confirmed by the lawyer as their own, persisted in X.asystent.session.json. */
  private confirmedAuthorAliases = new Map<string, string[]>();
  /**
   * QA R4 P0: per document, the own-side changes the lawyer approved in the window (kept tracked; see approveChange):
   * change id -> fingerprint of its content (approvalFingerprint, empty until first seen). An approval holds only while
   * the change with that id still has that content: a change split by typing, or an id reused for other content, drops it.
   */
  private approvedChanges = new Map<string, Map<string, string>>();
  /** D17: per-document permanent paragraph stableId ledger persisted in X.asystent.session.json. */
  private paragraphIdLedgers = new Map<string, ParagraphIdLedger>();
  /** D17: ordered paragraph snapshot (anchorId, stableId, container, text) of the last committed/loaded state per document. */
  private lastCommittedParagraphs = new Map<string, ParagraphLedgerEntry[]>();
  private docQueues = new Map<string, Promise<unknown>>();
  private activeDocId: string | null = null;
  private listeners = new Set<(event: HubEvent) => void>();
  /** PR10: R3 / A4 / R-WC1 / R-WC3 disk stamps, passive directory watchers and `doc:external_change` events. */
  private readonly externalWatch: ExternalWatch;
  /** PR10: R6 / R6b workspace compare, redline downloads and redline preview. */
  private readonly compare: CompareService;
  /** Zadania dla Asystenta (1A live selection in RAM + 1B private task queue persisted in sidecar only). */
  private readonly lawyerTasks = new LawyerTasksStore();
  /** Idle-safe T3 Code push bridge (`t3 thread send <threadId> -`) — zero blocking turn in chat. */
  private readonly t3Bridge: T3ThreadBridge;
  /** R-WC4: size, mtime and sha256 of each .klient.docx / .final.docx written by this hub session, keyed by outputPath. */
  private exportStamps = new Map<string, FileStamp>();
  /** R3: asks the editing windows of a document to save before an agent's operation (set by the server). */
  private editorFlushGate: EditorFlushGate | null = null;
  /** R3: the last flush wait per document, for measurements and the log. */
  readonly lastFlush = new Map<string, EditorFlushAck>();

  constructor(
    workspaceDir: string,
    defaultAuthor = '',
    options: {
      watchDebounceMs?: number;
      enableDiskWatch?: boolean;
      onRememberAuthor?: (author: string) => void;
      t3TargetFile?: string;
      t3SendRunner?: T3SendRunner;
    } = {},
  ) {
    this.onRememberAuthor = options.onRememberAuthor;
    this.t3Bridge = new T3ThreadBridge({
      persistPath: options.t3TargetFile,
      runner: options.t3SendRunner,
    });
    const host = this.createHost();
    this.externalWatch = new ExternalWatch(host, options);
    this.compare = new CompareService(host);
    this.workspaceDir = path.resolve(workspaceDir);
    fs.mkdirSync(this.workspaceDir, { recursive: true });
    this.realWorkspaceDir = fs.realpathSync(this.workspaceDir);
    this.authorConfigured = defaultAuthor.trim().length > 0;
    // QA R2 P1-6 (variant A): never default to a fictitious person name ("Jan Kowalski"). When no --author /
    // LEX_AUTHOR / saved author was configured, internal pre-export edits use generic "Prawnik" and the first
    // export prompts for the lawyer's real name and remembers it.
    this.defaultAuthor = defaultAuthor.trim() || 'Prawnik';
    const authorProblem = validateLawyerAuthorName(this.defaultAuthor);
    if (authorProblem) throw new Error(authorProblem);
  }

  isAuthorConfigured(): boolean {
    return this.authorConfigured;
  }

  /**
   * QA R2 P1-6 (variant A) + QA R3 P1: remembers the lawyer name entered on the first export when the hub started
   * without `--author`, `LEX_AUTHOR`, or a saved preference. Never overwrites an already-configured author (G7).
   * Adopts the pre-export `"Prawnik"` placeholder as a confirmed alias on any document edited before naming, so the
   * lawyer's own pre-export edits never flip into "changes of other authors".
   */
  private async rememberAuthorIfUnconfigured(author: string, exportedDocId?: string): Promise<boolean> {
    if (this.authorConfigured) return false;
    const trimmed = author.trim();
    if (!trimmed || isAssistantName(trimmed) || validateLawyerAuthorName(trimmed) !== null) return false;
    const placeholder = this.defaultAuthor;
    this.defaultAuthor = trimmed;
    this.authorConfigured = true;
    try {
      this.onRememberAuthor?.(trimmed);
    } catch {
      // Non-fatal: the in-memory session still remembers the author.
    }
    if (placeholder !== trimmed) {
      const affected = new Set(this.placeholderEditedDocs);
      if (exportedDocId) affected.add(exportedDocId);
      for (const docId of affected) {
        const session = this.sessions.get(docId);
        if (!session) continue;
        const raw = await session.snapshot(trimmed, { exportBlockers: false });
        const hasPlaceholder =
          raw.trackedChanges.some((c) => c.author === placeholder) ||
          raw.comments.some((c) => c.author === placeholder || c.replies.some((r) => r.author === placeholder));
        if (!hasPlaceholder) continue;
        const current = this.confirmedAliasesOf(docId);
        if (!current.includes(placeholder)) {
          this.confirmedAuthorAliases.set(docId, [...current, placeholder]);
          this.persistSession(session);
        }
        this.exportInfoCache.delete(session);
        const snapshot = await this.snapshotOf(session);
        const audit = this.auditFor(docId, session.projection);
        this.audits.set(docId, audit);
        this.emitState(docId, session.projection, snapshot, audit);
      }
      this.placeholderEditedDocs.clear();
    }
    return true;
  }

  /** R6b-B / R6c / R-WC3: marks the hub closed so no in-flight compare/PDF/watch runs after shutdown, closes watchers and terminates workers. */
  async close(): Promise<void> {
    this.closed = true;
    this.lawyerTasks.closeAllWaiters();
    this.externalWatch.dispose();
    await Promise.all([terminateCompareWorker(), terminatePdfWorker()]);
  }

  /**
   * PR10: the view of this hub that its collaborators get. Every member reads the hub or calls its method at call
   * time (never a bound copy), so a method replaced on the instance at runtime is the one that runs.
   */
  private createHost(): HubHost {
    const hub = this;
    return {
      get workspaceDir() { return hub.workspaceDir; },
      get realWorkspaceDir() { return hub.realWorkspaceDir; },
      get defaultAuthor() { return hub.defaultAuthor; },
      get authorConfigured() { return hub.authorConfigured; },
      isClosed: () => hub.closed,
      getSession: (docId) => hub.sessions.get(docId),
      emit: (event) => hub.emit(event),
      enqueueForDoc: (docId, task) => hub.enqueueForDoc(docId, task),
      appendLog: (docId, entry) => hub.appendLog(docId, entry),
      resolveSandboxPath: (inputPath, allowMissingFile) => hub.resolveSandboxPath(inputPath, allowMissingFile),
      resolveDerivedOutputPath: (realOriginalPath, suffix) => hub.resolveDerivedOutputPath(realOriginalPath, suffix),
      checkDerivedOutputTarget: (outputPath) => hub.checkDerivedOutputTarget(outputPath),
      sha256File: (filePath) => hub.sha256File(filePath),
    };
  }

  /**
   * R6b-B B1: constructs a derived output path `<realDir>/<stem><suffix>` WITHOUT resolving any symlink on the
   * output filename itself, verifying that `<realDir>` stays inside `this.realWorkspaceDir`.
   */
  private resolveDerivedOutputPath(realOriginalPath: string, suffix: string): string {
    const realDir = fs.realpathSync(path.dirname(realOriginalPath));
    if (realDir !== this.realWorkspaceDir && !realDir.startsWith(this.realWorkspaceDir + path.sep)) {
      throw new Error('Odmowa dostępu: katalog docelowy wykracza poza sandbox.');
    }
    const ext = path.extname(realOriginalPath);
    const stem = path.basename(realOriginalPath, ext);
    return path.join(realDir, `${stem}${suffix}`);
  }

  /**
   * R6b-B B1: checks a derived output path via lstatSync (never following symlinks).
   * Refuses if the target already exists as a symlink or any non-regular file (e.g. a directory).
   */
  private checkDerivedOutputTarget(outputPath: string): { exists: boolean; refusal?: string } {
    let stat: fs.Stats;
    try {
      stat = fs.lstatSync(outputPath);
    } catch (err) {
      if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') return { exists: false };
      return {
        exists: false,
        refusal: `Nie można sprawdzić pliku wynikowego „${path.basename(outputPath)}”; nic nie zapisano.`,
      };
    }
    const fileName = path.basename(outputPath);
    if (stat.isSymbolicLink()) {
      return {
        exists: true,
        refusal: `Odmowa zapisu: „${fileName}” jest dowiązaniem symbolicznym; nie zapisano pliku wynikowego, aby nie nadpisać innego pliku. Usuń lub zmień nazwę tego dowiązania.`,
      };
    }
    if (!stat.isFile()) {
      return {
        exists: true,
        refusal: `Odmowa zapisu: „${fileName}” nie jest zwykłym plikiem (np. jest katalogiem); nie zapisano pliku wynikowego.`,
      };
    }
    return { exists: true };
  }

  /**
   * Case files next to X.docx (.asystent.docx, .asystent.session.json, exports) get the same realpath
   * rule as X.docx: a symlink is accepted only when its target exists inside the workspace.
   */
  private assertCaseFileSafe(file: string): void {
    let stat: fs.Stats;
    try {
      stat = fs.lstatSync(file);
    } catch {
      return;
    }
    if (!stat.isSymbolicLink()) return;
    let real: string | undefined;
    try {
      real = fs.realpathSync(file);
    } catch {
      real = undefined;
    }
    if (real !== undefined && (real === this.realWorkspaceDir || real.startsWith(this.realWorkspaceDir + path.sep))) return;
    throw new Error(
      `Odmowa dostępu: plik „${path.basename(file)}” jest dowiązaniem symbolicznym, którego cel leży poza katalogiem roboczym lub nie istnieje ` +
      '(sprawdzono lstat i realpath); nie odczytano go ani nie zapisano.'
    );
  }

  private readSidecar(file: string): PersistedSessionSidecar | undefined {
    this.assertCaseFileSafe(file);
    return readSessionSidecar(file);
  }

  subscribe(listener: (event: HubEvent) => void): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  /**
   * PR4: the one way to publish document state. Bumps the per-document stateSeq, remembers it for the snapshot
   * (so the HTTP response carrying the same snapshot gets the same stamp) and stores the audit report.
   */
  private emitState(docId: string, model: DocumentModel, snapshot: DocumentSnapshot, audit: LegalAuditReport): number {
    const seq = (this.stateSeq.get(docId) ?? 0) + 1;
    this.stateSeq.set(docId, seq);
    this.snapshotSeq.set(snapshot, seq);
    this.audits.set(docId, audit);
    this.emit({ type: 'doc:state', docId, stateSeq: seq, hubEpoch: this.hubEpoch, payload: { model, snapshot, audit } });
    return seq;
  }

  /** PR4: the state stamp of a snapshot emitted by this hub (stateSeq is absent when the snapshot was never emitted). */
  stateStampOf(snapshot: DocumentSnapshot): { stateSeq?: number; hubEpoch: string } {
    const stateSeq = this.snapshotSeq.get(snapshot);
    return stateSeq === undefined ? { hubEpoch: this.hubEpoch } : { stateSeq, hubEpoch: this.hubEpoch };
  }

  /** PR4: the stateSeq of the last `doc:state` emitted for a document (0 when none yet). */
  currentStateSeq(docId: string): number {
    return this.stateSeq.get(docId) ?? 0;
  }

  private emit(event: HubEvent): void {
    for (const listener of this.listeners) {
      try {
        listener(event);
      } catch {
        // Isolate subscriber errors
      }
    }
  }

  /**
   * Demo/test only (server `--demo`, tests): seeds an EMPTY workspace with synthetic Polish legal .docx
   * samples (zero client data). Never called on the production path; the sample module is loaded here
   * on demand so a normal hub does not load it at all.
   */
  async ensureSampleContracts(): Promise<void> {
    const {
      buildSampleBipContractModel, buildSampleItContractModel, buildSampleNdaContractModel, generateSampleDocxBytes,
    } = await import('../core/sample-contracts');
    // Demo seeding builds models without a session; it reads their reasons the way a session would.
    const { collectSessionMetadata } = await import('../core/session-metadata');
    const existing = fs
      .readdirSync(this.realWorkspaceDir)
      .filter((f) => f.toLowerCase().endsWith('.docx') && !isDerivedArtifactName(f));

    if (existing.length > 0) return;

    const samples = await generateSampleDocxBytes();
    for (const sample of samples) {
      const target = path.join(this.realWorkspaceDir, sample.fileName);
      if (!fs.existsSync(target)) {
        fs.writeFileSync(target, sample.bytes);
      }
    }

    const seedSidecar = (model: DocumentModel, initialLogs: SessionLogEntry[]) => {
      const origPath = path.join(this.realWorkspaceDir, model.fileName);
      if (!fs.existsSync(origPath)) return;
      model.originalPath = origPath;
      model.workingPath = this.deriveSidecarPath(origPath, '.asystent.docx');
      model.sessionPath = this.deriveSidecarPath(origPath, '.asystent.session.json');
      model.originalSha256 = this.sha256File(origPath);
      this.writeSessionSidecar(model, collectSessionMetadata(model), initialLogs, []);
    };

    seedSidecar(buildSampleItContractModel(), [
      {
        id: 'log_init_1',
        timestamp: new Date().toISOString(),
        tool: 'open_document',
        status: 'applied',
        summary:
          'Załadowano przykładowy projekt umowy z aktywnymi uwagami strony przeciwnej i propozycjami Asystenta.',
      },
    ]);
    seedSidecar(buildSampleNdaContractModel(), []);
    seedSidecar(buildSampleBipContractModel(), [
      {
        id: 'log_init_bip_1',
        timestamp: new Date().toISOString(),
        tool: 'open_document',
        status: 'applied',
        summary:
          'Publiczny wzór BIP (bez danych klientów) z automatyczną numeracją Worda (<w:numPr>).',
      },
    ]);
  }

  /**
   * Strict realpath() sandbox verification (PRD §5).
   * Blocks path traversal (..) and symlink escapes outside workspaceDir.
   */
  resolveSandboxPath(inputPath: string, allowMissingFile = false): string {
    if (!inputPath || typeof inputPath !== 'string') {
      throw new Error('Nieprawidłowa ścieżka pliku.');
    }
    const candidate = path.isAbsolute(inputPath)
      ? path.resolve(inputPath)
      : path.resolve(this.realWorkspaceDir, inputPath);

    if (fs.existsSync(candidate)) {
      const real = fs.realpathSync(candidate);
      if (real !== this.realWorkspaceDir && !real.startsWith(this.realWorkspaceDir + path.sep)) {
        throw new Error('Odmowa dostępu: ścieżka wykracza poza dozwolony katalog roboczy (sandbox).');
      }
      return real;
    }

    if (!allowMissingFile) {
      throw new Error(`Plik nie istnieje w katalogu roboczym: ${path.basename(inputPath)}`);
    }

    const parent = path.dirname(candidate);
    if (!fs.existsSync(parent)) {
      throw new Error('Katalog docelowy nie istnieje w przestrzeni roboczej.');
    }
    const realParent = fs.realpathSync(parent);
    if (
      realParent !== this.realWorkspaceDir &&
      !realParent.startsWith(this.realWorkspaceDir + path.sep)
    ) {
      throw new Error('Odmowa dostępu: katalog docelowy wykracza poza sandbox.');
    }
    return path.join(realParent, path.basename(candidate));
  }

  private deriveSidecarPath(originalRealPath: string, suffix: string): string {
    const dir = path.dirname(originalRealPath);
    const ext = path.extname(originalRealPath);
    const stem = path.basename(originalRealPath, ext);
    return path.join(dir, `${stem}${suffix}`);
  }

  sha256File(filePath: string): string {
    const buf = fs.readFileSync(filePath);
    return crypto.createHash('sha256').update(buf).digest('hex');
  }

  listWorkspaceFiles(): WorkspaceFileSummary[] {
    const entries = fs.readdirSync(this.realWorkspaceDir, { withFileTypes: true });
    const files: WorkspaceFileSummary[] = [];
    for (const entry of entries) {
      if (!entry.isFile()) continue;
      const name = entry.name;
      if (!name.toLowerCase().endsWith('.docx')) continue;
      if (isDerivedArtifactName(name)) continue;
      const full = path.join(this.realWorkspaceDir, name);
      const stat = fs.statSync(full);
      const workingPath = this.deriveSidecarPath(full, '.asystent.docx');
      files.push({
        fileName: name,
        relativePath: name,
        sizeBytes: stat.size,
        hasWorkingCopy: fs.existsSync(workingPath),
        modifiedAt: stat.mtime.toISOString(),
      });
    }
    return files.sort((a, b) => a.fileName.localeCompare(b.fileName, 'pl'));
  }

  /**
   * QA R4 F4 (additive): the versions the lawyer sent (`X.final.docx`, `X.klient.docx`) in the workspace root, offered only
   * as "Wersja A" of a comparison (procedure, variant C: what you sent against what came back). Never opened for editing.
   */
  listSentFiles(): WorkspaceFileSummary[] {
    const files: WorkspaceFileSummary[] = [];
    for (const entry of fs.readdirSync(this.realWorkspaceDir, { withFileTypes: true })) {
      if (!entry.isFile() || !/\.(?:final|klient)\.docx$/i.test(entry.name)) continue;
      const stat = fs.statSync(path.join(this.realWorkspaceDir, entry.name));
      files.push({ fileName: entry.name, relativePath: entry.name, sizeBytes: stat.size, hasWorkingCopy: false, modifiedAt: stat.mtime.toISOString() });
    }
    return files.sort((a, b) => a.fileName.localeCompare(b.fileName, 'pl'));
  }

  /**
   * R6 (additive): lists `.redline.docx` files in the workspace root for read-only preview.
   * Never includes symlinks and never mixes redlines into `listWorkspaceFiles()`.
   */
  listRedlineFiles(): RedlineFileSummary[] {
    return this.compare.listRedlineFiles();
  }

  private resolveRedlinePreviewPath(relativePath: string): { fullPath: string; fileName: string; stat: fs.Stats } {
    return this.compare.resolveRedlinePreviewPath(relativePath);
  }

  /**
   * R6: parses a `.redline.docx` file purely in memory for read-only window preview.
   * Never creates `.asystent.docx` / `.asystent.session.json`, never registers a session, never writes to disk.
   */
  async getRedlinePreview(relativePath: string): Promise<RedlinePreviewData> {
    return this.compare.getRedlinePreview(relativePath);
  }

  /**
   * R6: returns in-memory `.redline.docx` bytes enriched with `w14:paraId` for read-only Folio viewing.
   * Never writes to disk.
   */
  async getRedlinePreviewBytes(relativePath: string): Promise<{ fileName: string; bytes: Uint8Array }> {
    return this.compare.getRedlinePreviewBytes(relativePath);
  }

  async saveUploadedDocx(
    originalFileName: string,
    buffer: Buffer,
    options: { overwrite?: boolean; source?: 'upload' | 'new_document' } = {},
  ): Promise<WorkspaceFileSummary> {
    const newDocument = options.source === 'new_document';
    const renameHint = newDocument ? 'Zmień nazwę nowego dokumentu.' : 'Zmień nazwę wgrywanego pliku.';
    const safeName = sanitizeUploadFileName(originalFileName);
    // Both checks run before anything is written (and the name check before the file is even parsed).
    const derived = derivedArtifactEnding(safeName);
    if (derived) {
      throw new Error(
        `nie zapisano: nazwa pliku „${safeName}” kończy się na „${derived.actual}” ` +
        '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter). ' +
        `TropWord zapisuje takie pliki jako ${derived.role}, więc ${newDocument ? 'zapisanie' : 'wgranie'} pod tą nazwą mogłoby ją zastąpić; ` +
        `plik nie został zapisany. ${renameHint}`
      );
    }
    const target = this.resolveSandboxPath(safeName, true);
    const existed = fs.existsSync(target);
    try {
      await assertSafeDocxZipSize(buffer);
      await this.openSession(buffer, { docId: 'upload', fileName: safeName });
      await assertWellFormedDocxXml(buffer);
    } catch (error) {
      if (existed) {
        throw unreadableFile(target, error);
      }
      if (error instanceof Error && /^(?:Plik \.docx |Część .+ przekracza dozwolony rozmiar)/.test(error.message)) {
        throw new Error(`Pliku „${path.basename(target)}” nie zapisano: ${error.message}`, { cause: error });
      }
      throw new Error(
        `Pliku „${path.basename(target)}” nie udało się odczytać i nie został zapisany. Sprawdź, czy to prawidłowy plik .docx.`,
        { cause: error },
      );
    }
    if (!options.overwrite && fs.existsSync(target)) {
      const existing = fs.statSync(target);
      throw new Error(
        `Plik „${path.basename(target)}” już istnieje w katalogu roboczym (rozmiar ${existing.size} B, zmieniony ${existing.mtime.toISOString()}); ` +
        `nie nadpisano go. ${renameHint}`
      );
    }
    this.readSidecar(this.deriveSidecarPath(target, '.asystent.session.json'));
    writeFileAtomicSync(target, buffer);
    const stat = fs.statSync(target);
    return {
      fileName: safeName,
      relativePath: safeName,
      sizeBytes: stat.size,
      hasWorkingCopy: false,
      modifiedAt: stat.mtime.toISOString(),
    };
  }

  /**
   * Creates a new clean `.docx` file from a built-in TropWord Legal Design v0 template,
   * never overwrites existing files, and opens it directly in `draft` (`Własny projekt`) mode.
   */
  async createDocumentFromTemplate(input: {
    fileName: string;
    template: import('../core/document-templates').DocumentTemplateId;
    fontPreset?: import('../core/document-templates').DocumentFontPreset;
  }) {
    const {
      DOCUMENT_TEMPLATES,
      DOCUMENT_FONT_PRESETS,
      generateTemplateDocxBuffer,
    } = await import('../core/document-templates');

    const validTemplate = DOCUMENT_TEMPLATES.find((t) => t.id === input.template);
    if (!validTemplate) {
      throw new Error('Nieznany szablon nowego dokumentu.');
    }
    const fontPreset = input.fontPreset ?? 'calibri';
    if (!DOCUMENT_FONT_PRESETS.some((f) => f.id === fontPreset)) {
      throw new Error('Nieznany profil czcionki nowego dokumentu.');
    }

    const rawName = (input.fileName || '').trim() || validTemplate.defaultFileName;
    if (/[\\/]/.test(rawName)) {
      throw new Error('Nazwa nowego dokumentu nie może zawierać ścieżek ani znaków „/” lub „\\”. Wpisz samą nazwę pliku.');
    }
    // eslint-disable-next-line no-control-regex
    if (/[<>:"|?*\x00-\x1f\u202A-\u202E\u2066-\u2069]/.test(rawName)) {
      throw new Error('Nazwa nowego dokumentu zawiera niedozwolone znaki (< > : " | ? *). Użyj liter, cyfr, spacji, myślnika lub podkreślenia.');
    }
    const stem = rawName.replace(/\.docx$/i, '').replace(/[. ]+$/g, '');
    if (!stem || /^\.+$/.test(stem)) {
      throw new Error('Podaj właściwą nazwę pliku przed rozszerzeniem .docx.');
    }
    const withExt = rawName.toLowerCase().endsWith('.docx') ? rawName : `${rawName}.docx`;
    const bytes = await generateTemplateDocxBuffer({
      template: validTemplate.id,
      fontPreset,
      author: this.defaultAuthor,
      title: withExt.replace(/\.docx$/i, '').replace(/[_-]+/g, ' '),
    });
    const saved = await this.saveUploadedDocx(withExt, Buffer.from(bytes), { overwrite: false, source: 'new_document' });
    const opened = await this.openDocument(saved.relativePath, 'draft');
    return {
      file: saved,
      docId: opened.docId,
      model: opened.model,
      snapshot: opened.snapshot,
      audit: opened.audit,
      logs: this.getSessionLogs(opened.docId),
    };
  }

  /**
   * Serializes all mutations per docId in strict FIFO order (PRD §3).
   */
  private enqueueForDoc<T>(docId: string, task: () => Promise<T>): Promise<T> {
    const previous = this.docQueues.get(docId) ?? Promise.resolve();
    const run = previous.catch(() => undefined).then(task);
    this.docQueues.set(docId, run);
    return run;
  }

  getActiveDocId(): string | null {
    return this.activeDocId;
  }

  /**
   * R3h item 4: the window shows this open document; it becomes the active one (MCP tools without a docId act on the
   * document the lawyer sees). False when it is not open.
   */
  activateDocument(docId: string): boolean {
    if (!this.sessions.has(docId)) return false;
    this.activeDocId = docId;
    return true;
  }

  getDocument(docId: string): DocumentModel | undefined {
    return this.sessions.get(docId)?.projection;
  }

  private async openSession(bytes: Uint8Array, meta: Partial<EngineOpenMeta> & Pick<EngineOpenMeta, 'docId' | 'fileName'>): Promise<EngineSession> {
    const prepared = await normalizeDuplicateRevisions(bytes);
    return FolioEngineSession.open(prepared, {
      originalPath: '',
      workingPath: '',
      sessionPath: '',
      originalSha256: '',
      mode: 'review',
      docRevision: 1,
      lastCheckpointAt: null,
      ...meta,
    });
  }

  /**
   * runLegalAudit with a memo. Reused only when the model object, docRevision, open verification flags,
   * the checks and includeOrphanSpaces are all unchanged and the stored report was not replaced meanwhile.
   */
  /** @internal exposed for tests */
  auditForTest(docId: string, model: DocumentModel, checks?: AuditCheckType[], options?: { includeOrphanSpaces?: boolean }): LegalAuditReport {
    const report = this.auditFor(docId, model, checks, options);
    this.audits.set(docId, report);
    return report;
  }

  private auditFor(docId: string, model: DocumentModel, checks?: AuditCheckType[], options?: { includeOrphanSpaces?: boolean }): LegalAuditReport {
    const resolvedChecks = checks && checks.length > 0 ? checks : DEFAULT_AUDIT_CHECKS;
    const ownAuthors = [...this.ownAuthors(docId)].sort();
    const key = `${model.mode}|${ownAuthors.join('\0')}|${resolvedChecks.join(',')}|${options?.includeOrphanSpaces === true ? 'orphans' : ''}`;
    const flags = countOpenVerificationFlags(model);
    const memo = this.auditMemo.get(docId);
    if (
      memo &&
      memo.model === model &&
      memo.blocks === model.blocks &&
      memo.comments === model.comments &&
      memo.docRevision === model.docRevision &&
      memo.flags === flags &&
      memo.key === key &&
      this.audits.get(docId) === memo.report
    ) {
      return memo.report;
    }
    const report = runLegalAudit(model, resolvedChecks, {
      ...options,
      ownAuthors,
    });
    this.auditMemo.set(docId, {
      model,
      blocks: model.blocks,
      comments: model.comments,
      docRevision: model.docRevision,
      flags,
      key,
      report,
    });
    return report;
  }

  getAudit(docId: string): LegalAuditReport | undefined {
    return this.audits.get(docId);
  }

  getSessionLogs(docId: string): SessionLogEntry[] {
    return this.logs.get(docId) ?? [];
  }

  getDecisionLog(docId: string): LawyerDecisionRecord[] {
    return this.decisions.get(docId) ?? [];
  }

  private appendLog(docId: string, entry: Omit<SessionLogEntry, 'id' | 'timestamp'>): SessionLogEntry {
    const full: SessionLogEntry = {
      id: `log_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
      timestamp: new Date().toISOString(),
      ...entry,
    };
    const list = this.logs.get(docId) ?? [];
    // R4g B6: the whole log is kept (it is the trace of the session); nothing is cut.
    list.unshift(full);
    this.logs.set(docId, list);
    this.emit({ type: 'session:log', docId, payload: full });
    return full;
  }

  private appendDecision(
    docId: string,
    record: Omit<LawyerDecisionRecord, 'id' | 'timestamp'>
  ): LawyerDecisionRecord {
    const full: LawyerDecisionRecord = {
      id: `dec_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
      timestamp: new Date().toISOString(),
      ...record,
    };
    const list = this.decisions.get(docId) ?? [];
    list.push(full);
    this.decisions.set(docId, list);
    return full;
  }

  async openDocument(filePath: string, mode: WorkMode = 'review') {
    return this.loadDocument(filePath, mode);
  }

  private async loadDocument(
    filePath: string,
    mode: WorkMode,
    reset = false
  ): Promise<{
    docId: string;
    fileName: string;
    docRevision: number;
    mode: WorkMode;
    restoredFromCheckpoint: boolean;
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
    externalChange?: ExternalChangeNotice;
  }> {
    const realOriginal = this.resolveSandboxPath(filePath, false);
    if (!realOriginal.toLowerCase().endsWith('.docx')) {
      throw new Error('Można otwierać wyłącznie pliki .docx.');
    }

    const fileName = path.basename(realOriginal);
    const derived = derivedArtifactEnding(fileName);
    if (derived) {
      // Checked: only the ending of the name (case-insensitive) and whether `<stem>.docx` exists next to it.
      const originalExists = fs.existsSync(path.join(path.dirname(realOriginal), `${derived.stem}.docx`));
      throw new Error(
        `nie zastosowano: nazwa pliku „${fileName}” kończy się na „${derived.actual}” ` +
        '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter; zawartości pliku nie otwierano). ' +
        `TropWord zapisuje takie pliki jako ${derived.role}, więc to nie jest oryginał. ` +
        (originalExists
          ? `Oryginał „${derived.stem}.docx” leży w tym samym katalogu; otwórz go.`
          : `W tym samym katalogu nie ma pliku „${derived.stem}.docx”, który byłby oryginałem; wskaż oryginał.`)
      );
    }
    const docId = crypto.createHash('sha1').update(realOriginal).digest('hex').slice(0, 12);
    const workingPath = this.deriveSidecarPath(realOriginal, '.asystent.docx');
    const sessionPath = this.deriveSidecarPath(realOriginal, '.asystent.session.json');

    this.assertCaseFileSafe(workingPath);

    // If already loaded in memory, check disk stamps before returning live state (R-WC1 / G2):
    // never silently return a stale cached session after X.docx or X.asystent.docx changed on disk.
    const existing = this.sessions.get(docId);
    if (existing && !reset) {
      const changed = this.detectExternalChange(docId, realOriginal, workingPath, 'open');
      this.activeDocId = docId;
      const live = existing.projection;
      const snapshot = await this.snapshotOf(existing, 'full');
      const audit = this.audits.get(docId) ?? this.auditFor(docId, live);
      this.audits.set(docId, audit);
      if (changed) {
        this.emit({ type: 'doc:external_change', docId, payload: changed });
      }
      this.emitState(docId, live, snapshot, audit);
      return {
        docId,
        fileName,
        docRevision: live.docRevision,
        mode: live.mode,
        restoredFromCheckpoint: true,
        model: live,
        snapshot,
        audit,
        ...(changed ? { externalChange: changed } : {}),
      };
    }

    const raw = this.readSidecar(sessionPath);
    const restoredFromCheckpoint = !reset && fs.existsSync(workingPath);
    const sourcePath = restoredFromCheckpoint ? workingPath : realOriginal;
    let originalBuffer: Buffer;
    try {
      originalBuffer = fs.readFileSync(realOriginal);
    } catch (error) {
      throw unreadableFile(realOriginal, error);
    }
    const originalSha256 = crypto.createHash('sha256').update(originalBuffer).digest('hex');
    let sourceBuffer: Buffer;
    try {
      sourceBuffer = restoredFromCheckpoint ? fs.readFileSync(sourcePath) : originalBuffer;
      if (reset || restoredFromCheckpoint) await assertWellFormedDocxXml(sourceBuffer, originalBuffer);
    } catch (error) {
      throw unreadableFile(sourcePath, error);
    }

    const openMeta: EngineOpenMeta = {
      docId,
      fileName,
      originalPath: realOriginal,
      workingPath,
      sessionPath,
      originalSha256,
      mode,
      docRevision: 1,
      lastCheckpointAt: restoredFromCheckpoint ? fs.statSync(workingPath).mtime.toISOString() : null,
    };
    const session = await this.openSession(sourceBuffer, openMeta).catch((error: unknown) => {
      throw unreadableFile(sourcePath, error);
    });
    const model = session.projection;

    const rawPersistedLedger = parsePersistedLedger(raw?.paragraphIds);
    const needsOriginalBaseline = Boolean(
      restoredFromCheckpoint &&
        raw &&
        (!rawPersistedLedger ||
          (rawPersistedLedger.rev !== undefined && rawPersistedLedger.rev < raw.docRevision)),
    );
    const originalEntries = needsOriginalBaseline
      ? await this.extractOriginalParagraphEntries(originalBuffer, openMeta)
      : undefined;

    this.restoreSidecarForLoadedSession({
      docId,
      session,
      workingPath,
      sessionPath,
      restoredFromCheckpoint,
      sourceBuffer,
      raw,
      reset,
      originalEntries,
    });
    if (reset) {
      const resetSnap = await this.snapshotOf(session, 'none');
      this.lawyerTasks.preserveAcrossReload(docId, resetSnap, {
        fallbackRawList: raw?.lawyerInstructions,
        fallbackRawSeq: raw?.lawyerInstructionSeq,
        reset: true,
      });
      if (this.lawyerTasks.hasTasks(docId)) this.persistSession(session);
    }

    // R4g D10: the lawyer learns at opening that the export will refuse this package, not at the end of the work.
    const namespaceWarning = await namespaceBindingWarning(session.lastGoodBytes).catch(() => undefined);
    if (namespaceWarning) this.namespaceWarnings.set(docId, namespaceWarning);
    else this.namespaceWarnings.delete(docId);
    // The trial export that fills the lists of blockers compares with the opened original.
    this.originalBytes.set(docId, originalBuffer);
    const snapshot = await this.snapshotOf(session, 'full');
    const audit = this.auditFor(docId, model);
    if (reset && fs.existsSync(workingPath)) fs.unlinkSync(workingPath);
    this.recordFileStamps(docId, realOriginal, workingPath);
    this.sessions.set(docId, session);
    this.activeDocId = docId;
    this.audits.set(docId, audit);

    this.emitState(docId, model, snapshot, audit);

    return {
      docId,
      fileName,
      docRevision: model.docRevision,
      mode: model.mode,
      restoredFromCheckpoint,
      model,
      snapshot,
      audit,
    };
  }

  private async extractOriginalParagraphEntries(
    originalBuffer: Buffer,
    meta: EngineOpenMeta,
  ): Promise<ParagraphLedgerEntry[] | undefined> {
    try {
      const withIds = await withParaIds(originalBuffer);
      const parsed = await parseDocxBuffer(withIds, meta);
      return extractParagraphEntries(parsed.blocks);
    } catch {
      return undefined;
    }
  }

  /**
   * R-WC2: restores persisted sidecar metadata into a freshly opened or reloaded session.
   * - Happy path (matching `workingSha256`, legacy sidecar without `workingSha256`, or non-checkpoint load):
   *   restores verbatim, byte-for-byte identical to pre-R-WC2 behavior.
   * - External edit detected (`restoredFromCheckpoint && raw.workingSha256 && actualSha !== raw.workingSha256`):
   *   re-pairs `changeReasons` and `verifications` by content fingerprint (never bare `w:id`), fails closed
   *   on ambiguous/missing matches (marks them "do sprawdzenia"), and records an `ExternalWorkingCopyWarning`.
   */
  private restoreSidecarForLoadedSession(params: {
    docId: string;
    session: EngineSession;
    workingPath: string;
    sessionPath: string;
    restoredFromCheckpoint: boolean;
    sourceBuffer: Buffer;
    raw: PersistedSessionSidecar | undefined;
    reset?: boolean;
    /** D17 / R-WC1: true when invoked during an explicit reload after an external disk change. */
    externalReload?: boolean;
    /** D17 / m3: baseline paragraph entries from `X.docx` when opening a checkpoint whose ledger is missing or stale. */
    originalEntries?: readonly ParagraphLedgerEntry[];
  }): void {
    const { docId, session, workingPath, sessionPath, restoredFromCheckpoint, sourceBuffer, raw, reset, externalReload, originalEntries } = params;
    const currentEntries = extractParagraphEntries(session.projection.blocks);
    const previousInMemoryLedger = this.paragraphIdLedgers.get(docId);
    const previousCommittedEntries = this.lastCommittedParagraphs.get(docId);
    const persistedLedger = parsePersistedLedger(raw?.paragraphIds);
    const combinedPreviousLedger = mergeParagraphIdLedgers(persistedLedger, previousInMemoryLedger);

    this.externalWorkingCopyWarnings.delete(docId);
    if (reset || !raw) {
      this.workingSidecarSha256.delete(docId);
      this.confirmedAuthorAliases.delete(docId);
      this.approvedChanges.delete(docId);
      if (!raw) {
        if (!reset) this.lawyerTasks.loadFromSidecar(docId, undefined, undefined);
        // D17 / M1: carry forward in-memory history on reset or reload without sidecar; fresh open gets initial ledger.
        if (reset || previousInMemoryLedger || previousCommittedEntries) {
          this.paragraphIdLedgers.set(
            docId,
            carryForwardLedgerOnEpochBump({
              previousLedger: previousInMemoryLedger,
              previousEntries: previousCommittedEntries,
              nextEntries: currentEntries,
              nextRevision: session.projection.docRevision,
              markChangedTextRemoved: true,
            }),
          );
        } else {
          this.paragraphIdLedgers.set(docId, createInitialLedger(currentEntries, 1, session.projection.docRevision));
        }
        this.lastCommittedParagraphs.set(docId, currentEntries);
        return;
      }
    }

    const expectedWorkingSha256 =
      typeof raw.workingSha256 === 'string' && raw.workingSha256.length > 0 ? raw.workingSha256 : undefined;
    const actualWorkingSha256 = restoredFromCheckpoint
      ? crypto.createHash('sha256').update(sourceBuffer).digest('hex')
      : undefined;

    if (!reset && expectedWorkingSha256) {
      this.workingSidecarSha256.set(docId, expectedWorkingSha256);
    } else {
      this.workingSidecarSha256.delete(docId);
    }

    const externallyEditedWorkingCopy = Boolean(
      restoredFromCheckpoint &&
        expectedWorkingSha256 &&
        actualWorkingSha256 &&
        actualWorkingSha256 !== expectedWorkingSha256,
    );

    try {
      let changeReasonsToRestore = raw.changeReasons;
      let warning: ExternalWorkingCopyWarning | undefined;

      if (externallyEditedWorkingCopy) {
        const repaired = repairChangeReasonsOnExternalEdit({
          workingFileName: path.basename(workingPath),
          expectedSha256: expectedWorkingSha256!,
          actualSha256: actualWorkingSha256!,
          model: session.projection,
          storedChangeReasons: raw.changeReasons,
          storedFingerprints: raw.changeFingerprints,
        });
        changeReasonsToRestore = repaired.changeReasons;
        warning = repaired.warning;
      }

      session.restorePersisted({
        docRevision: raw.docRevision,
        mode: raw.mode,
        metadata: { changeReasons: changeReasonsToRestore, commentMeta: raw.commentMeta },
      });
      if (raw.log) {
        this.logs.set(
          docId,
          raw.log.map((entry) => {
            if (!entry.verifications) return entry;
            const verifications = normalizeCitationVerifications(entry.verifications);
            return { ...entry, verifications, needsVerification: hasOpenVerificationFlag(verifications) };
          }),
        );
      }
      if (raw.decisions) this.decisions.set(docId, raw.decisions);
      if (Array.isArray(raw.internalComments)) this.internalComments.set(docId, raw.internalComments);
      if (Array.isArray(raw.commentIdentities)) this.identities.set(docId, raw.commentIdentities);
      if (!reset) {
        this.lawyerTasks.loadFromSidecar(docId, raw.lawyerInstructions, raw.lawyerInstructionSeq);
      }
      if (!reset && Array.isArray(raw.confirmedAuthorAliases)) {
        const cleanedAliases = Array.from(
          new Set(
            raw.confirmedAuthorAliases.filter(
              (alias): alias is string =>
                typeof alias === 'string' &&
                alias.trim().length > 0 &&
                alias !== this.defaultAuthor &&
                !isAssistantName(alias) &&
                !findXmlIllegalCharacter(alias),
            ),
          ),
        );
        if (cleanedAliases.length > 0) this.confirmedAuthorAliases.set(docId, cleanedAliases);
        else this.confirmedAuthorAliases.delete(docId);
      } else {
        this.confirmedAuthorAliases.delete(docId);
      }
      const approved = !reset && Array.isArray(raw.approvedChangeIds) ? raw.approvedChangeIds.filter((id): id is string => typeof id === 'string' && id.length > 0) : [];
      const prints = raw.approvedFingerprints && typeof raw.approvedFingerprints === 'object' ? raw.approvedFingerprints : {};
      // An approval without a valid content fingerprint is dropped (fail closed: the change is an open proposal again).
      const bound = approved.filter((id) => Object.hasOwn(prints, id) && typeof prints[id] === 'string' && /^[0-9a-f]{64}$/.test(prints[id]));
      if (bound.length > 0) this.approvedChanges.set(docId, new Map(bound.map((id) => [id, prints[id]])));
      else this.approvedChanges.delete(docId);

      // D17 / M1 / m3: restore paragraphId ledger on normal checkpoint reopen, or carry forward across epoch bumps
      // (reset, external reload, externally modified working copy, fresh load with orphaned sidecar, or missing/stale ledger).
      const staleOrMissingLedger = Boolean(
        restoredFromCheckpoint &&
          (!persistedLedger || (persistedLedger.rev !== undefined && persistedLedger.rev < raw.docRevision)),
      );
      if (reset || !restoredFromCheckpoint || externallyEditedWorkingCopy || externalReload || staleOrMissingLedger) {
        const previousSnapshots: Array<readonly ParagraphLedgerEntry[]> = [];
        if (originalEntries) previousSnapshots.push(originalEntries);
        if (previousCommittedEntries) previousSnapshots.push(previousCommittedEntries);
        this.paragraphIdLedgers.set(
          docId,
          carryForwardLedgerOnEpochBump({
            previousLedger: combinedPreviousLedger,
            previousSnapshots,
            nextEntries: currentEntries,
            nextRevision: session.projection.docRevision,
            markChangedTextRemoved: true,
          }),
        );
      } else {
        this.paragraphIdLedgers.set(
          docId,
          sanitizeParagraphIdLedger(raw.paragraphIds, currentEntries, session.projection.docRevision),
        );
      }
      this.lastCommittedParagraphs.set(docId, currentEntries);

      if (warning) {
        this.externalWorkingCopyWarnings.set(docId, warning);
        this.appendLog(docId, {
          tool: 'open_document',
          status: 'applied',
          summary: warning.message,
        });
      }
    } catch (error) {
      throw unreadableFile(sessionPath, error);
    }
  }

  private writeSessionSidecar(
    model: DocumentModel,
    metadata: SessionMetadata,
    logOverride?: SessionLogEntry[],
    decisionsOverride?: LawyerDecisionRecord[]
  ): void {
    const workingSha256 = this.workingSidecarSha256.get(model.docId);
    const changeFingerprints = buildChangeFingerprints(model, metadata.changeReasons);
    const confirmedAliases = this.confirmedAliasesOf(model.docId);
    const sidecar: PersistedSessionSidecar = {
      docId: model.docId,
      fileName: model.fileName,
      originalSha256: model.originalSha256,
      ...(workingSha256 ? { workingSha256 } : {}),
      docRevision: model.docRevision,
      mode: model.mode,
      savedAt: new Date().toISOString(),
      changeReasons: metadata.changeReasons,
      ...(changeFingerprints ? { changeFingerprints } : {}),
      commentMeta: metadata.commentMeta,
      decisions: decisionsOverride ?? this.decisions.get(model.docId) ?? [],
      log: logOverride ?? this.logs.get(model.docId) ?? [],
      ...((this.internalComments.get(model.docId)?.length ?? 0) > 0 ? { internalComments: this.internalComments.get(model.docId) } : {}),
      ...((this.identities.get(model.docId)?.length ?? 0) > 0
        && ((this.internalComments.get(model.docId)?.length ?? 0) > 0 || this.lawyerTasks.hasCommentLinks(model.docId))
        ? { commentIdentities: this.identities.get(model.docId) }
        : {}),
      ...(confirmedAliases.length > 0 ? { confirmedAuthorAliases: confirmedAliases } : {}),
      ...((this.approvedChanges.get(model.docId)?.size ?? 0) > 0
        ? { approvedChangeIds: [...this.approvedChanges.get(model.docId)!.keys()], approvedFingerprints: Object.fromEntries(this.approvedChanges.get(model.docId)!) }
        : {}),
      ...(this.paragraphIdLedgers.get(model.docId) ? { paragraphIds: this.paragraphIdLedgers.get(model.docId) } : {}),
      ...this.lawyerTasks.serializeForSidecar(model.docId),
    };

    if (model.sessionPath) {
      this.readSidecar(model.sessionPath);
      writeFileAtomicSync(model.sessionPath, JSON.stringify(sidecar, null, 2));
    }
  }

  private confirmedAliasesOf(docId: string): string[] {
    return [...(this.confirmedAuthorAliases.get(docId) ?? [])];
  }

  private ownAuthors(docId?: string): Set<string> {
    const own = new Set(['Asystent', this.defaultAuthor]);
    if (docId) {
      for (const alias of this.confirmedAuthorAliases.get(docId) ?? []) {
        own.add(alias);
      }
    }
    return own;
  }

  /**
   * What the snapshot says about the exports (EKS-08): `full` runs the trial exports for this revision (once, then kept):
   * opening a document and inspect_document. `cached` (the snapshots sent after an operation) attaches the lists only
   * when the trial for this revision is already there; otherwise the lists are left out and `exportInfoRevision`
   * is absent, and the window asks for them (`getExportInfo`) when the export screen is opened. `none` is for the steps
   * inside an operation that read only the changes. An empty list is only ever sent together with its revision.
   */
  private async snapshotOf(session: EngineSession, lists: 'full' | 'cached' | 'none' = 'cached'): Promise<DocumentSnapshot> {
    const docId = session.projection.docId;
    const own = this.ownAuthors(docId);
    const confirmedAliases = this.confirmedAliasesOf(docId);
    // P3000: the raw export blockers are read only by the 'full' lists (as the known refusals of exportInfo); the
    // 'cached' lists replace or drop them and the 'none' callers read only changes and comments.
    const raw = await session.snapshot(this.defaultAuthor, { exportBlockers: lists === 'full' });
    // R4c: every change leaves the hub with the fingerprint of its content; the export confirmation is bound to it.
    const trackedChanges = raw.trackedChanges
      .filter((change) => !(own.has(change.author) && change.author !== 'Asystent' && change.canAcceptOnCleanExport && change.resolutionMessage !== FOLIO_STORY_RESOLUTION_MESSAGE && /^(?:pkg|part):/.test(change.changeId)))
      .map((change) => {
        const adjusted =
          confirmedAliases.length > 0 &&
          change.resolutionMessage === FOLIO_STORY_RESOLUTION_MESSAGE &&
          own.has(change.author)
            ? { ...change, canAcceptOnCleanExport: true }
            : change;
        return { ...adjusted, fingerprint: changeFingerprint(adjusted) };
      })
      .map((change) => (this.checkApproval(docId, change) ? { ...change, approved: true } : change));
    // QA R4 P0: an approval whose change is gone (rejected, merged by the clean export, re-keyed by the old engine on reopen)
    // is forgotten; a re-keyed or changed change is then shown as an open proposal again (still tracked: the safe side).
    const approvedSet = this.approvedChanges.get(docId);
    if (approvedSet && lists !== 'none') {
      const present = new Set(raw.trackedChanges.map((change) => change.changeId));
      for (const id of approvedSet.keys()) if (!present.has(id)) approvedSet.delete(id);
    }
    const comments = await this.decorateComments(session, raw.comments);
    const namespaceWarning = this.namespaceWarnings.get(docId);
    const externalWorkingCopyWarning = this.externalWorkingCopyWarnings.get(docId);
    const lostMarks = this.lostMarksOf(docId);
    const authorAliasWarnings = detectAuthorAliasWarnings({
      trackedChanges,
      comments,
      defaultAuthor: this.defaultAuthor,
      confirmedAliases,
    });
    const lawyerInstructions = this.lawyerTasks.reconcile(
      docId,
      { anchors: raw.anchors, trackedChanges, comments },
      this.paragraphIdLedgers.get(docId),
    );
    const snapshot = {
      ...raw,
      trackedChanges,
      comments,
      ...(namespaceWarning ? { namespaceWarning } : {}),
      ...(externalWorkingCopyWarning ? { externalWorkingCopyWarning } : {}),
      ...(lostMarks.length > 0 ? { lostInternalMarks: lostMarks } : {}),
      ...(authorAliasWarnings.length > 0 ? { authorAliasWarnings } : {}),
      ...(confirmedAliases.length > 0 ? { confirmedAuthorAliases: confirmedAliases } : {}),
      ...(lawyerInstructions.length > 0 ? { lawyerInstructions } : {}),
      assistantListenerCount: this.getTaskListenerCount(),
      t3ThreadBound: this.t3Bridge.isBound(),
      claudeHookConnected: this.lawyerTasks.getClaudeHookListenerCount() > 0,
    };
    if (lists === 'none') return snapshot;
    const revision = session.projection.docRevision;
    const cached = this.exportInfoCache.get(session);
    const info = cached && cached.revision === revision ? cached.info : lists === 'full' ? await this.exportInfo(session, snapshot) : undefined;
    if (!info) {
      const { clientExportBlockers: _redline, cleanExportBlockers: _clean, ...unknown } = snapshot;
      return unknown;
    }
    return {
      ...snapshot,
      clientExportBlockers: info.redline,
      cleanExportBlockers: info.clean,
      assistantComments: info.assistantComments,
      exportInfoRevision: revision,
      ...(info.redlineWithComments ? { clientExportBlockersWithComments: info.redlineWithComments } : {}),
      ...(info.hiddenText ? { hiddenText: info.hiddenText } : {}),
      ...(info.missingFonts && info.missingFonts.length > 0 ? { missingFonts: info.missingFonts } : {}),
    };
  }

  /** The lists of what blocks each export for the current revision of the document (the window asks for them). */
  async getExportInfo(docId: string): Promise<Pick<DocumentSnapshot, 'docRevision' | 'exportInfoRevision' | 'clientExportBlockers' | 'cleanExportBlockers' | 'assistantComments' | 'clientExportBlockersWithComments' | 'hiddenText' | 'authorAliasWarnings' | 'confirmedAuthorAliases' | 'missingFonts'>> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const { docRevision, exportInfoRevision, clientExportBlockers, cleanExportBlockers, assistantComments, clientExportBlockersWithComments, hiddenText, authorAliasWarnings, confirmedAuthorAliases, missingFonts } =
        await this.snapshotOf(session, 'full');
      return {
        docRevision,
        exportInfoRevision,
        clientExportBlockers,
        cleanExportBlockers,
        assistantComments,
        clientExportBlockersWithComments,
        hiddenText,
        ...(authorAliasWarnings ? { authorAliasWarnings } : {}),
        ...(confirmedAuthorAliases ? { confirmedAuthorAliases } : {}),
        ...(missingFonts && missingFonts.length > 0 ? { missingFonts } : {}),
      };
    });
  }

  private persistSession(session: EngineSession): void {
    this.writeSessionSidecar(session.projection, session.exportMetadata());
  }

  /**
   * Runs one step on the session; if it throws, the session returns to its last good bytes
   * before the error goes on (audit A6: a failure must never leave a half-changed model behind).
   */
  private async guarded<T>(session: EngineSession, step: () => Promise<T> | T): Promise<T> {
    try {
      return await step();
    } catch (error) {
      try {
        await session.rollback();
      } catch {
        // The caller needs the original failure; a failed rollback must not replace it.
      }
      throw error;
    }
  }

  private async foreignViolation(
    before: Uint8Array,
    after: Uint8Array,
    resolved: readonly ForeignChangeKey[],
    dropComments: boolean,
    allowAddedCopies = false,
    own = this.ownAuthors(),
    edit?: OperationEdit,
  ): Promise<string | null> {
    const [left, right] = await Promise.all([readForeignPackageParts(before), readForeignPackageParts(after)]);
    return describeForeignInvariantViolation(
      collectForeignElements(left, own),
      collectForeignElements(right, own),
      resolved,
      { dropComments, allowAddedCopies, canonical: true, edit },
    );
  }

  /**
   * Saves the session after an operation. A refused guard returns its sentence; any failure
   * (a guard, an invalid write, an unexpected error) leaves the session on its last good bytes.
   */
  private async commitSession(
    session: EngineSession,
    resolved: readonly ForeignChangeKey[],
    edit?: OperationEdit,
  ): Promise<string | null> {
    try {
      await this.saveWorkingCopy(session.projection.docId, resolved, edit);
      return null;
    } catch (error) {
      if (error instanceof ForeignInvariantError) return error.message;
      throw error;
    }
  }

  /**
   * Saves atomic, verified checkpoint to <name>.asystent.docx + <name>.asystent.session.json
   * (PRD review pkt 10b):
   * 1. The engine serialises the working copy (untouched ZIP parts stay byte-for-byte identical).
   * 2. Write temp file + fsync.
   * 3. Read back the temp file, validate its XML parts, and let the engine verify it.
   * 4. Atomic renameSync to workingPath.
   * Any failure returns the session to its last good bytes. NEVER touches the original .docx file.
   */
  async saveWorkingCopy(docId: string, resolved: readonly ForeignChangeKey[] = [], edit?: OperationEdit): Promise<{
    workingFileName: string;
    workingPath: string;
    sessionPath: string;
    savedAt: string;
    docRevision: number;
    verified: boolean;
  }> {
    const session = this.sessions.get(docId);
    if (!session) {
      throw new Error(`Nie znaleziono otwartego dokumentu o ID ${docId}`);
    }
    return this.guarded(session, () => this.writeVerifiedCopy(docId, session, resolved, edit));
  }

  private async writeVerifiedCopy(docId: string, session: EngineSession, resolved: readonly ForeignChangeKey[], edit?: OperationEdit) {
    const model = session.projection;

    this.readSidecar(model.sessionPath);

    // Ensure workingPath strictly stays inside sandbox and never equals originalPath
    const safeWorking = this.resolveSandboxPath(model.workingPath, true);
    if (safeWorking === model.originalPath) {
      throw new Error('Blokada bezpieczeństwa: próba nadpisania pliku oryginalnego.');
    }

    this.assertNoExternalChange(docId, model.originalPath, safeWorking);
    const bytes = await session.serialize();
    // Provable self-compare: identical bytes with no resolved keys and no draft edit cannot violate foreign invariants.
    const selfCompare = equalBytes(session.lastGoodBytes, bytes);
    if (!(selfCompare && resolved.length === 0 && !edit)) {
      const violation = await this.foreignViolation(session.lastGoodBytes, bytes, resolved, false, false, this.ownAuthors(docId), edit);
      if (violation) {
        throw new ForeignInvariantError(violation);
      }
    }

    // Atomic verified write: tmp -> fsync -> read-back verify -> rename
    const tmpPath = `${safeWorking}.tmp.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 6)}`;
    let fd: number;
    try {
      fd = fs.openSync(tmpPath, 'w', 0o600);
    } catch (err) {
      throw lawyerWriteError(safeWorking, err);
    }
    try {
      fs.writeSync(fd, bytes, 0, bytes.byteLength, 0);
      fs.fsyncSync(fd);
    } catch (err) {
      fs.closeSync(fd);
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // Ignore cleanup failure
      }
      throw lawyerWriteError(safeWorking, err);
    }
    fs.closeSync(fd);

    let verified: VerifiedBytes;
    try {
      const verifyBuf = fs.readFileSync(tmpPath);
      // The guards checked `bytes`; only those bytes may be renamed into place.
      if (Buffer.compare(verifyBuf, Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)) !== 0) {
        throw new Error('Bajty odczytane z pliku tymczasowego różnią się od bajtów sprawdzonych przez strażników (porównano bajt po bajcie).');
      }
      await assertWellFormedDocxXml(verifyBuf, session.lastGoodBytes);
      verified = await session.verify(verifyBuf);
    } catch (err) {
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // Ignore cleanup failure
      }
      throw new Error(
        `Anulowano zapis kopii roboczej. ${
          err instanceof Error ? err.message : 'uszkodzony pakiet OOXML'
        }`
      );
    }

    // R-WC3 review #2: re-check external changes synchronously right before rename so an external edit
    // landing during async verification is never silently overwritten or absorbed, and refresh only the working stamp.
    try {
      this.assertNoExternalChange(docId, model.originalPath, safeWorking);
    } catch (err) {
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // Ignore cleanup failure
      }
      throw err;
    }
    try {
      fs.renameSync(tmpPath, safeWorking);
    } catch (err) {
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // Ignore cleanup failure
      }
      throw lawyerWriteError(safeWorking, err);
    }
    this.recordWorkingStamp(docId, model.originalPath, safeWorking);
    const workingSha256 =
      this.externalWatch.stampsOf(docId)?.working?.sha256 ??
      crypto.createHash('sha256').update(bytes).digest('hex');
    this.workingSidecarSha256.set(docId, workingSha256);

    const savedAt = new Date().toISOString();
    session.markSaved(verified, savedAt);
    const afterEntries = extractParagraphEntries(session.projection.blocks);
    const beforeEntries = this.lastCommittedParagraphs.get(docId) ?? afterEntries;
    const prevLedger = this.paragraphIdLedgers.get(docId) ?? createInitialLedger(beforeEntries);
    this.paragraphIdLedgers.set(docId, advanceParagraphIdLedger(prevLedger, beforeEntries, afterEntries, model.docRevision));
    this.lastCommittedParagraphs.set(docId, afterEntries);
    this.persistSession(session);
    this.emit({ type: 'doc:revision', docId, payload: { docRevision: model.docRevision, savedAt } });

    return {
      workingFileName: path.basename(safeWorking),
      workingPath: safeWorking,
      sessionPath: model.sessionPath,
      savedAt,
      docRevision: model.docRevision,
      verified: true,
    };
  }

  async resetToOriginal(docId: string): Promise<{
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  }> {
    return this.enqueueForDoc(docId, async () => {
      const current = this.sessions.get(docId)?.projection;
      if (!current) throw new Error(`Nie znaleziono dokumentu ${docId}`);

      // R-WC1 / G1: never unlink a working copy changed outside LexDocx, and refuse resetting when X.docx changed externally.
      const recorded = this.externalWatch.stampsOf(docId);
      if (recorded) {
        const working = externalChange(current.workingPath, recorded.working);
        if (working) {
          const info: ExternalChangeNotice = {
            fileName: path.basename(current.workingPath),
            role: 'kopia robocza',
            change: working,
            message: externalChangeMessage(current.workingPath, 'kopia robocza', working, 'reset'),
          };
          this.emit({ type: 'doc:external_change', docId, payload: info });
          throw new ExternalChangeError(info);
        }
        const original = externalChange(current.originalPath, recorded.original);
        if (original) {
          if (original === 'changed') {
            // Preserve G3: if the original on disk is unreadable/corrupt XML, report the unreadable-file refusal.
            let origBuf: Buffer;
            try {
              origBuf = fs.readFileSync(current.originalPath);
              await assertWellFormedDocxXml(origBuf, origBuf);
            } catch (error) {
              throw unreadableFile(current.originalPath, error);
            }
          }
          const info: ExternalChangeNotice = {
            fileName: path.basename(current.originalPath),
            role: 'oryginał',
            change: original,
            message: externalChangeMessage(current.originalPath, 'oryginał', original, 'reset'),
          };
          this.emit({ type: 'doc:external_change', docId, payload: info });
          throw new ExternalChangeError(info);
        }
      }

      const { model, snapshot, audit } = await this.loadDocument(current.originalPath, current.mode, true);
      this.emit({ type: 'doc:revision', docId, payload: { docRevision: model.docRevision, savedAt: null } });
      return { model, snapshot, audit };
    });
  }

  /**
   * R-WC1 / G2: discards the in-memory session and reloads the document from disk, refreshing disk stamps so
   * inspect_document reflects the new disk content and subsequent saves work again without restarting the hub.
   * Refuses if the in-memory session holds unsaved or diverged Assistant changes unless `confirm: true` is passed.
   */
  async reloadDocument(
    docId: string,
    options: { confirm?: boolean } = {},
  ): Promise<{
    docId: string;
    fileName: string;
    docRevision: number;
    mode: WorkMode;
    restoredFromCheckpoint: boolean;
    reloadedFrom: string;
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  }> {
    if (options.confirm !== undefined && typeof options.confirm !== 'boolean') {
      throw new Error('Pole confirm przeładowania musi być wartością logiczną (true lub false).');
    }
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new DocumentNotFoundError(docId);
      const current = session.projection;
      const realOriginal = current.originalPath;
      const workingPath = current.workingPath;
      const sessionPath = current.sessionPath;

      if (!fs.existsSync(realOriginal)) {
        const info: ExternalChangeNotice = {
          fileName: path.basename(realOriginal),
          role: 'oryginał',
          change: 'removed',
          message: externalChangeMessage(realOriginal, 'oryginał', 'removed', 'open'),
        };
        this.emit({ type: 'doc:external_change', docId, payload: info });
        throw new ExternalChangeError(info);
      }

      this.assertCaseFileSafe(workingPath);
      const recorded = this.externalWatch.stampsOf(docId);
      const origChange = recorded ? externalChange(realOriginal, recorded.original) : null;
      const workChange = recorded ? externalChange(workingPath, recorded.working) : null;

      // Decide which disk file to load:
      // - If X.asystent.docx was modified or created externally -> load X.asystent.docx.
      // - Else if X.docx was modified externally -> load X.docx (do not mask external original edits behind stale checkpoint).
      // - Otherwise -> normal precedence (X.asystent.docx if present, else X.docx).
      const loadFromWorking =
        workChange === 'changed' || workChange === 'created'
          ? fs.existsSync(workingPath)
          : origChange === 'changed'
            ? false
            : fs.existsSync(workingPath);
      const sourcePath = loadFromWorking ? workingPath : realOriginal;

      let originalBuffer: Buffer;
      let originalStamp: FileStamp | null = null;
      try {
        const origStat = fs.statSync(realOriginal);
        originalBuffer = fs.readFileSync(realOriginal);
        const origHash = crypto.createHash('sha256').update(originalBuffer).digest('hex');
        originalStamp = { size: originalBuffer.byteLength, mtimeMs: origStat.mtimeMs, sha256: origHash };
      } catch (error) {
        throw unreadableFile(realOriginal, error);
      }
      const originalSha256 = originalStamp.sha256;

      let sourceBuffer: Buffer;
      let workingStamp: FileStamp | null = null;
      try {
        if (loadFromWorking) {
          const workStat = fs.statSync(sourcePath);
          sourceBuffer = fs.readFileSync(sourcePath);
          workingStamp = {
            size: sourceBuffer.byteLength,
            mtimeMs: workStat.mtimeMs,
            sha256: crypto.createHash('sha256').update(sourceBuffer).digest('hex'),
          };
        } else {
          sourceBuffer = originalBuffer;
          workingStamp = stampFile(workingPath);
        }
        await assertWellFormedDocxXml(sourceBuffer, loadFromWorking ? originalBuffer : sourceBuffer);
      } catch (error) {
        throw unreadableFile(sourcePath, error);
      }

      const raw = loadFromWorking ? this.readSidecar(sessionPath) : undefined;

      // Guard unsaved / diverged Assistant changes in memory unless confirm: true.
      const dirtyParagraphsCount = (current.dirtyAnchors?.length ?? 0) + (current.commentsDirty ? 1 : 0);
      const currentSnap = await this.snapshotOf(session, 'none');
      const assistantChangesCount = currentSnap.trackedChanges.filter((c) => c.author === 'Asystent').length;
      const assistantCommentsCount = currentSnap.comments.reduce(
        (sum, thread) =>
          sum +
          (thread.author === 'Asystent' ? 1 : 0) +
          thread.replies.filter((reply) => reply.author === 'Asystent').length,
        0,
      );
      const differsFromSource = Buffer.compare(Buffer.from(session.lastGoodBytes), sourceBuffer) !== 0;
      const hasAtRiskAssistantWork =
        dirtyParagraphsCount > 0 ||
        ((assistantChangesCount > 0 || assistantCommentsCount > 0) && differsFromSource);

      if (hasAtRiskAssistantWork && options.confirm !== true) {
        const parts: string[] = [];
        if (assistantChangesCount > 0) parts.push(`zmiany śledzone Asystenta: ${assistantChangesCount}`);
        if (assistantCommentsCount > 0) parts.push(`komentarze Asystenta: ${assistantCommentsCount}`);
        if (dirtyParagraphsCount > 0) parts.push(`niezapisane zmiany w pamięci: ${dirtyParagraphsCount}`);
        throw new ReloadConfirmationRequiredError(
          `Nie przeładowano dokumentu „${current.fileName}”: bieżąca sesja w pamięci zawiera niezapisane lub rozbieżne z dyskiem zmiany Asystenta (${parts.join(', ')}; sprawdzono zmiany Asystenta w pamięci, stan niezapisanych akapitów oraz porównano bajty sesji z plikiem „${path.basename(sourcePath)}” na dysku). Potwierdź przeładowanie (confirm: true), aby odrzucić te zmiany i wczytać plik z dysku.`,
          { assistantChangesCount, assistantCommentsCount, dirtyParagraphsCount },
        );
      }

      const reloadMeta: EngineOpenMeta = {
        docId,
        fileName: current.fileName,
        originalPath: realOriginal,
        workingPath,
        sessionPath,
        originalSha256,
        mode: current.mode,
        docRevision: 1,
        lastCheckpointAt: loadFromWorking ? fs.statSync(workingPath).mtime.toISOString() : null,
      };
      const nextSession = await this.openSession(sourceBuffer, reloadMeta).catch((error: unknown) => {
        throw unreadableFile(sourcePath, error);
      });
      const model = nextSession.projection;

      const externalDiskChange = workChange === 'changed' || workChange === 'created' || origChange === 'changed';
      if (loadFromWorking && raw) {
        const rawPersistedLedger = parsePersistedLedger(raw.paragraphIds);
        const needsOriginalBaseline =
          !rawPersistedLedger ||
          (rawPersistedLedger.rev !== undefined && rawPersistedLedger.rev < raw.docRevision);
        const originalEntries = needsOriginalBaseline
          ? await this.extractOriginalParagraphEntries(originalBuffer, reloadMeta)
          : undefined;
        this.restoreSidecarForLoadedSession({
          docId,
          session: nextSession,
          workingPath,
          sessionPath,
          restoredFromCheckpoint: true,
          sourceBuffer,
          raw,
          externalReload: externalDiskChange,
          originalEntries,
        });
        const reloadedSnap = await this.snapshotOf(nextSession, 'none');
        this.lawyerTasks.preserveAcrossReload(docId, reloadedSnap, {
          fallbackRawList: raw.lawyerInstructions,
          fallbackRawSeq: raw.lawyerInstructionSeq,
        });
      } else {
        const prevLedger = mergeParagraphIdLedgers(
          parsePersistedLedger(raw?.paragraphIds),
          this.paragraphIdLedgers.get(docId),
        );
        const prevEntries = this.lastCommittedParagraphs.get(docId);
        const reloadedEntries = extractParagraphEntries(nextSession.projection.blocks);
        this.externalWorkingCopyWarnings.delete(docId);
        this.workingSidecarSha256.delete(docId);
        this.confirmedAuthorAliases.delete(docId);
        this.approvedChanges.delete(docId);
        this.paragraphIdLedgers.set(
          docId,
          carryForwardLedgerOnEpochBump({
            previousLedger: prevLedger,
            previousEntries: prevEntries,
            nextEntries: reloadedEntries,
            nextRevision: model.docRevision,
            markChangedTextRemoved: true,
          }),
        );
        this.lastCommittedParagraphs.set(docId, reloadedEntries);
        this.decisions.delete(docId);
        this.internalComments.delete(docId);
        this.identities.delete(docId);
        this.foundIdentities.delete(docId);
        const reloadedSnap = await this.snapshotOf(nextSession, 'none');
        this.lawyerTasks.preserveAcrossReload(docId, reloadedSnap, {
          fallbackRawList: raw?.lawyerInstructions,
          fallbackRawSeq: raw?.lawyerInstructionSeq,
        });
        if (this.lawyerTasks.hasTasks(docId)) this.persistSession(nextSession);
      }

      this.savedFrom.delete(docId);
      this.loggedCleanDecisionKey.delete(docId);
      this.latestExports.delete(`${docId}:clean`);
      this.latestExports.delete(`${docId}:redline`);
      this.latestExports.delete(`${docId}:pdf`);

      const namespaceWarning = await namespaceBindingWarning(nextSession.lastGoodBytes).catch(() => undefined);
      if (namespaceWarning) this.namespaceWarnings.set(docId, namespaceWarning);
      else this.namespaceWarnings.delete(docId);

      this.originalBytes.set(docId, originalBuffer);
      const snapshot = await this.snapshotOf(nextSession, 'full');
      const audit = this.auditFor(docId, model);
      this.recordFileStamps(docId, realOriginal, workingPath, { original: originalStamp, working: workingStamp });
      this.sessions.set(docId, nextSession);
      this.activeDocId = docId;
      this.audits.set(docId, audit);

      this.appendLog(docId, {
        tool: 'reload_document',
        status: 'applied',
        summary: `Przeładowano dokument z dysku (${path.basename(sourcePath)}, rev.${model.docRevision}).`,
      });
      this.emitState(docId, model, snapshot, audit);
      this.emit({ type: 'doc:revision', docId, payload: { docRevision: model.docRevision, savedAt: model.lastCheckpointAt } });

      return {
        docId,
        fileName: current.fileName,
        docRevision: model.docRevision,
        mode: model.mode,
        restoredFromCheckpoint: loadFromWorking,
        reloadedFrom: path.basename(sourcePath),
        model,
        snapshot,
        audit,
      };
    });
  }

  async setWorkMode(docId: string, mode: WorkMode): Promise<DocumentModel> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      session.setMode(mode);
      const blocked = await this.commitSession(session, []);
      if (blocked) throw new ForeignInvariantError(blocked);
      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      return model;
    });
  }

  async resolveChange(
    docId: string,
    changeId: string,
    action: 'accept' | 'reject'
  ): Promise<{
    result: ApplyResult;
    decision?: LawyerDecisionRecord;
    decisionMessage: string;
    /** Additive: the part of decisionMessage about comments kept where the decided text was (same words); absent when none. */
    retainedCommentsNote?: string;
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;

      const beforeSnap = await this.snapshotOf(session, 'none');
      const beforeBytes = session.lastGoodBytes;
      const targetChange = beforeSnap.trackedChanges.find((c) => c.changeId === changeId);
      const targetAuthor = targetChange?.author || 'Nieznany';
      const decided = changeId.startsWith('pkg:')
        ? { res: { status: 'rejected', reason: targetChange?.resolutionMessage ?? 'Nie znaleziono zmiany w dokumencie.' } as ApplyResult, changeIds: [] as string[] }
        : await this.decideOneChange(session, beforeSnap.trackedChanges, changeId, action);
      const res = decided.res;

      let decision: LawyerDecisionRecord | undefined;
      let retained: RetainedCommentNotice[] = [];
      if (res.status === 'applied') {
        retained = await retainedCommentsAfterTextRemoval(beforeBytes, session.lastGoodBytes, this.ownAuthors(docId));
        const changeIds = decided.changeIds;
        decision = this.appendDecision(docId, {
          decidedBy: this.defaultAuthor,
          action,
          targetAuthor,
          count: changeIds.length,
          changeIds,
        });
        const retainedLog = LexDocxHubService.formatRetainedCommentsNote(retained, 'single');
        this.appendLog(docId, {
          tool: action === 'accept' ? 'accept_change' : 'reject_change',
          status: 'applied',
          anchorId: targetChange?.anchorId,
          summary: [
            `${action === 'accept' ? 'Przyjęto' : 'Odrzucono'} zmianę ${changeId} (${targetAuthor})`,
            retainedLog,
          ].filter(Boolean).join(' '),
          decision,
        });
        const approved = this.approvedChanges.get(docId);
        if (approved) for (const id of changeIds) approved.delete(id);
        this.lawyerTasks.recordChangeOutcomes(docId, changeIds, action === 'reject' ? 'rejected' : 'accepted');
        this.persistSession(session);
      }

      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      const place = targetChange?.locationLabel;
      const reasonNamesPlace = Boolean(res.reason && place && res.reason.includes(place));
      // result.reason stays the engine sentence (the agent and the logs keep the anchor id). The window notice uses the card's words.
      const retainedNote = decision ? LexDocxHubService.formatRetainedCommentsNote(retained, 'single') : '';
      const rawDecisionMessage = decision
        ? [`${action === 'accept' ? 'Przyjęto' : 'Odrzucono'} zmianę i zapisano decyzję w .session.json.`, retainedNote].filter(Boolean).join(' ')
        : [res.reason, place && !reasonNamesPlace ? `Miejsce zmiany ${place}.` : undefined].filter(Boolean).join(' ');
      const anchorIds = snapshot.anchors.map((anchor) => anchor.anchorId);
      const decisionMessage = humanizeLawyerMessage(rawDecisionMessage, anchorIds);
      const retainedCommentsNote = retainedNote ? humanizeLawyerMessage(retainedNote, anchorIds) : undefined;
      return { result: res, decision, decisionMessage, ...(retainedCommentsNote ? { retainedCommentsNote } : {}), model, snapshot, audit };
    });
  }

  /** D15: lawyer-facing notice for comments kept in place when a decision removes anchored text. */
  private static formatRetainedCommentsNote(
    retained: readonly RetainedCommentNotice[],
    mode: 'single' | 'bulk',
  ): string {
    if (retained.length === 0) return '';
    if (mode === 'single' && retained.length === 1) {
      const [only] = retained;
      const where = /^p_\d+$/.test(only!.place) ? `w akapicie ${only!.place}` : `w miejscu ${only!.place}`;
      return `Komentarz ${only!.author} zostawiono ${where}.`;
    }
    const places = [...new Set(retained.map((comment) => comment.place))];
    return `Komentarze zostawione w miejscu usuniętego tekstu: ${retained.length} (${places.join(', ')}).`;
  }

  /**
   * One accept or reject inside the document queue, saved through the foreign guard. Returns the engine result (a refused
   * guard turns it into `rejected` with the guard's sentence) and, when applied, every change id it decided. Shared by
   * resolveChange and the one-by-one fallback of a bulk decision the guard refused as a whole.
   */
  private async decideOneChange(
    session: EngineSession,
    trackedChanges: readonly TrackedChangeSummary[],
    changeId: string,
    action: 'accept' | 'reject',
    keyIndex?: ForeignKeyIndex,
  ): Promise<{ res: ApplyResult; changeIds: string[] }> {
    const targetChange = trackedChanges.find((c) => c.changeId === changeId);
    // Keys of the foreign elements this decision may remove: the target and the changes in its paragraph (where
    // related changes live). A related change outside them gets no exemption, so the guard refuses instead of
    // passing; computing keys for every change cost 33 s with 300 foreign changes (R2 measurement).
    // R5b-E (E1): the paragraph marks with a change of their own (`part:word/document.xml:w:ins:<w:id>`), keyed before the
    // decision (one scan): folio decides such a mark together with a proposed paragraph and names it `chg_<w:id>`.
    const index = keyIndex ?? this.foreignKeyIndexFor(session, trackedChanges, targetChange ? [targetChange] : []);

    const res: ApplyResult = action === 'accept'
      ? await this.guarded(session, () => session.acceptChange(changeId, this.defaultAuthor))
      : await this.guarded(session, () => session.rejectChange(changeId, this.defaultAuthor));
    if (res.status !== 'applied') return { res, changeIds: [] };

    const changeIds = LexDocxHubService.decidedIds(changeId, res);
    const blocked = await this.commitSession(session, this.decisionKeys(trackedChanges, index, changeId, changeIds));
    if (blocked) return { res: { ...res, status: 'rejected', reason: blocked }, changeIds: [] };
    return { res, changeIds };
  }

  /** The id of a decided change followed by the related ids the engine decided with it. */
  private static decidedIds(changeId: string, res: ApplyResult): string[] {
    const changeIds = [changeId];
    for (const related of res.relatedChangeIds ?? []) {
      if (!changeIds.includes(related)) changeIds.push(related);
    }
    return changeIds;
  }

  /**
   * Keys of the foreign elements the decisions on `targets` may remove: each target and the changes in its paragraph, plus
   * the paragraph marks with a change of their own. Identities (part, element, w:id, author) do not depend on the state of
   * the session, so one index serves every decision made from the same list.
   */
  private foreignKeyIndexFor(
    session: EngineSession,
    trackedChanges: readonly TrackedChangeSummary[],
    targets: readonly TrackedChangeSummary[],
  ): ForeignKeyIndex {
    const anchors = new Set(targets.map((change) => change.anchorId));
    const targetIds = new Set(targets.map((change) => change.changeId));
    const wanted = trackedChanges.filter((change) => targetIds.has(change.changeId) || anchors.has(change.anchorId)).map((change) => change.changeId);
    const byChange = session.foreignChangeKeysByChange
      ? session.foreignChangeKeysByChange(wanted)
      : new Map(wanted.map((id) => [id, session.foreignChangeKeys([id])]));
    const markIds = trackedChanges.filter((change) => /^part:word\/document\.xml:w:(?:ins|del):\d+$/.test(change.changeId)).map((change) => change.changeId);
    return { byChange, markKeys: markIds.length ? session.foreignChangeKeys(markIds) : [] };
  }

  /** The keys one decision is exempt from the guard for: `changeIds` is the target and what the engine decided with it. */
  private decisionKeys(
    trackedChanges: readonly TrackedChangeSummary[],
    index: ForeignKeyIndex,
    targetId: string,
    changeIds: readonly string[],
  ): ForeignChangeKey[] {
    const target = trackedChanges.find((change) => change.changeId === targetId);
    const known = new Set(trackedChanges
      .filter((change) => change.changeId === targetId || (target && change.anchorId === target.anchorId))
      .map((change) => change.changeId));
    // R5b-E (E1): a related change the engine decided with this one is keyed by its own id; folio names the mark of
    // the paragraph before a proposed one `chg_<w:id>` while the list shows it as `part:word/document.xml:w:ins:<w:id>`
    // (in another anchor), so its key is looked up by that w:id too.
    const keysOf = (id: string): ForeignChangeKey[] =>
      (known.has(id) ? index.byChange.get(id) : undefined) ?? this.markKeysOf(index, id);
    return changeIds.flatMap(keysOf);
  }

  /** The keys of the paragraph mark folio names `chg_<w:id>` (empty for any other id). */
  private markKeysOf(index: ForeignKeyIndex, id: string): ForeignChangeKey[] {
    const number = /^chg_(\d+)$/.exec(id)?.[1];
    return number === undefined ? [] : index.markKeys.filter((key) => key.revisionId === number);
  }

  /**
   * The fallback of a bulk decision the guard refused as a whole: the same changes decided as when each is decided by
   * itself (decideOneChange), in this order, with far fewer guard checks than one per change. A group of changes is decided
   * by one engine pass and saved once with the keys of what it decided (tryGroup); a group the guard refuses is halved
   * until the refused change is found, which is then decided on its own like the single button does (a refusal leaves it
   * open); the rest of the halved group goes back to the queue. The group size starts at half the list, doubles after a
   * saved group and halves after a refused one (adaptive group testing), so a few refused changes cost a few
   * searches, not one save per change.
   */
  private async decideInGroups(
    session: EngineSession,
    trackedChanges: readonly TrackedChangeSummary[],
    keyIndex: ForeignKeyIndex,
    order: readonly TrackedChangeSummary[],
    action: 'accept' | 'reject',
    progress: GroupProgress,
  ): Promise<void> {
    const single = async (change: TrackedChangeSummary): Promise<boolean> => {
      if (progress.committedIds.includes(change.changeId)) return true;
      try {
        const one = await this.decideOneChange(session, trackedChanges, change.changeId, action, keyIndex);
        if (one.res.status === 'applied') {
          progress.committedIds.push(...one.changeIds.filter((id) => !progress.committedIds.includes(id)));
          return true;
        }
        progress.lastRefusal = one.res.reason ?? progress.lastRefusal;
      } catch (error) {
        // The session is back on its last good bytes (guarded); the changes decided so far are saved and recorded by the caller.
        progress.lastRefusal = error instanceof Error ? error.message : String(error);
      }
      return false;
    };
    const tryGroup = async (group: readonly TrackedChangeSummary[]): Promise<boolean> => {
      const done = new Set(progress.committedIds);
      const pending = group.filter((change) => !done.has(change.changeId));
      if (pending.length === 0) return true;
      if (pending.length === 1) return single(pending[0]!);
      try {
        // One engine pass over the group (the engine's own batch: far cheaper than one operation per change on folio),
        // then one save through the guard with the keys of what it decided.
        const outcome = await this.guarded(session, () =>
          session.resolveChangesByAuthor(action, undefined, pending, this.defaultAuthor));
        const decided = outcome.changeIds.filter((id) => !done.has(id));
        // Nothing decided (e.g. the engine would not batch these): not saved; the caller goes on with smaller groups.
        if (decided.length === 0) {
          // Review R5: an engine pass that decided nothing must not leave anything behind either.
          await session.rollback();
          return false;
        }
        const blocked = await this.commitSession(session, decided.flatMap((id) => keyIndex.byChange.get(id) ?? this.markKeysOf(keyIndex, id)));
        if (!blocked) {
          progress.committedIds.push(...decided);
          return true;
        }
        progress.lastRefusal = blocked;
      } catch (error) {
        // guarded / saveWorkingCopy returned the session to its last good bytes.
        progress.lastRefusal = error instanceof Error ? error.message : String(error);
      }
      return false;
    };

    const queue = [...order];
    let size = Math.max(1, Math.ceil(queue.length / 2));
    while (queue.length > 0) {
      const group = queue.splice(0, Math.min(size, queue.length));
      if (await tryGroup(group)) {
        size = Math.min(size * 2, Math.max(1, queue.length));
        continue;
      }
      size = Math.max(1, Math.floor(group.length / 2));
      if (group.length === 1) continue; // decided (and refused) on its own above
      // Find one refused change: the left half is tried first; saved, the refused one is on the right; refused, it is in
      // it and the right half (not looked at yet) goes back to the queue.
      let candidate = group.filter((change) => !progress.committedIds.includes(change.changeId));
      const back: TrackedChangeSummary[][] = [];
      while (candidate.length > 1) {
        const middle = Math.ceil(candidate.length / 2);
        const left = candidate.slice(0, middle);
        const right = candidate.slice(middle);
        if (await tryGroup(left)) {
          candidate = right;
        } else {
          back.unshift(right);
          candidate = left.length === 1 ? [] : left;
        }
      }
      // A lone candidate that was not tried yet (it stayed after saved halves): decide it on its own.
      if (candidate.length === 1) await single(candidate[0]!);
      queue.unshift(...back.flat());
    }
  }

  /** What an approval is bound to: the content of the change, not its place (anchors move when paragraphs are inserted). */
  private static approvalFingerprint(change: Pick<TrackedChangeSummary, 'author' | 'kind' | 'date' | 'oldText' | 'newText'> & { partName?: string }): string {
    return crypto.createHash('sha256').update(JSON.stringify([change.author, change.kind, change.date, change.oldText, change.newText, change.partName ?? '']), 'utf8').digest('hex');
  }

  /** True while the approved change still has the content it had when approved; a mismatch drops the approval. */
  private checkApproval(docId: string, change: TrackedChangeSummary): boolean {
    const approved = this.approvedChanges.get(docId);
    const bound = approved?.get(change.changeId);
    if (bound === undefined) return false;
    // Only a change of the lawyer's own side can be approved (an alias taken back or another --author: no longer).
    if (bound === LexDocxHubService.approvalFingerprint(change) && this.ownAuthors(docId).has(change.author)) return true;
    approved!.delete(change.changeId);
    return false;
  }

  /** Validates and records one own-side approval in memory (caller persists, snapshots and emits state). */
  private applyOneApproval(
    docId: string,
    session: EngineSession,
    byId: ReadonlyMap<string, TrackedChangeSummary>,
    listed: ReadonlySet<string>,
    ownAuthors: ReadonlySet<string>,
    changeId: string,
    options?: { skipAlreadyApproved?: boolean },
  ):
    | { ok: true; skippedAlreadyApproved?: true; changeIds: string[]; decision?: LawyerDecisionRecord; result: ApplyResult }
    | { ok: false; reason: string; result: ApplyResult } {
    const target = byId.get(changeId);
    if (!target) {
      const reason = 'Nie znaleziono zmiany w dokumencie.';
      return { ok: false, reason, result: { status: 'rejected', reason } };
    }
    if (!ownAuthors.has(target.author)) {
      const reason = `Zmianę autora „${target.author}” przyjmujesz w treści dokumentu (przycisk „Przyjmij” przy zmianie drugiej strony).`;
      return { ok: false, reason, result: { status: 'rejected', reason } };
    }
    if (changeId.startsWith('pkg:') || !isChangeActionAvailable(target, 'accept')) {
      const reason = target.resolutionMessage ?? 'Tej zmiany nie można przyjąć w TropWord.';
      return { ok: false, reason, result: { status: 'rejected', reason } };
    }
    if (options?.skipAlreadyApproved && this.checkApproval(docId, target)) {
      return { ok: true, skippedAlreadyApproved: true, changeIds: [changeId], result: { status: 'applied', changeId } as ApplyResult };
    }
    const siblings = session.exportMetadata().changeReasons[changeId]?.proposalChangeIds ?? [];
    const companions = (target as { companionChangeIds?: string[] }).companionChangeIds ?? [];
    const changeIds = [...new Set([changeId, ...siblings, ...companions])].filter((id) => listed.has(id));
    const approved = this.approvedChanges.get(docId) ?? new Map<string, string>();
    for (const id of changeIds) {
      const change = byId.get(id);
      approved.set(id, change ? LexDocxHubService.approvalFingerprint(change) : '');
    }
    this.approvedChanges.set(docId, approved);
    const decision = this.appendDecision(docId, {
      decidedBy: this.defaultAuthor,
      action: 'accept',
      targetAuthor: target.author,
      count: changeIds.length,
      changeIds,
      context: 'tracked_for_client',
    });
    this.appendLog(docId, {
      tool: 'accept_change',
      status: 'applied',
      anchorId: target.anchorId,
      summary: `Przyjęto zmianę ${changeId} (${target.author}); pozostaje zmianą śledzoną w wersji dla klienta`,
      decision,
    });
    const result = { status: 'applied', changeId, relatedChangeIds: changeIds.filter((id) => id !== changeId) } as ApplyResult;
    return { ok: true, changeIds, decision, result };
  }

  /**
   * QA R4 P0: "Przyjmij" in the window on a change of the lawyer's own side (Asystent or the lawyer and the confirmed aliases)
   * approves it without resolving it. The change stays a tracked change in the working copy, so `.klient.docx` shows it to the
   * other side under the lawyer's name (as the procedure promises) instead of as silently changed text; the clean export
   * accepts it as before, and "Odrzuć" still rejects it. Nothing in the docx changes; the approval is kept additively in the
   * session file (`approvedChangeIds`) and logged as an `accept` with `context: "tracked_for_client"`. A change of another
   * author is refused here (the window decides it with resolveChange, as in Word).
   */
  async approveChange(docId: string, changeId: string): Promise<{
    result: ApplyResult;
    decision?: LawyerDecisionRecord;
    decisionMessage: string;
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      const before = await this.snapshotOf(session, 'none');
      const byId = new Map(before.trackedChanges.map((change) => [change.changeId, change]));
      const listed = new Set(byId.keys());
      const outcome = this.applyOneApproval(docId, session, byId, listed, this.ownAuthors(docId), changeId);
      if (outcome.ok) {
        this.lawyerTasks.recordChangeOutcomes(docId, outcome.changeIds, 'accepted');
        this.persistSession(session);
      }
      const result = outcome.result;
      const decision = outcome.ok ? outcome.decision : undefined;
      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      const decisionMessage = decision
        ? 'Przyjęto zmianę. W wersji dla klienta będzie widoczna jako Twoja zmiana śledzona; w wersji czystej zostanie wprowadzona do tekstu.'
        : result.reason ?? 'Nie przyjęto zmiany.';
      return { result, decision, decisionMessage, model, snapshot, audit };
    });
  }

  /**
   * Batch version of `approveChange`: approves `changeIds` in order in one queue turn with a single session persist,
   * snapshot and state broadcast, stopping at the first refusal with the same reasons and session.json entries as N
   * single approvals.
   */
  async approveChanges(docId: string, changeIds: readonly string[]): Promise<{
    approvedCount: number;
    requestedCount: number;
    approvedChangeIds: string[];
    decisions: LawyerDecisionRecord[];
    stoppedAt?: { changeId: string; reason: string };
    decisionMessage: string;
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      const before = await this.snapshotOf(session, 'none');
      const byId = new Map(before.trackedChanges.map((change) => [change.changeId, change]));
      const listed = new Set(byId.keys());
      const ownAuthors = this.ownAuthors(docId);
      let approvedCount = 0;
      const approvedChangeIds: string[] = [];
      const decisions: LawyerDecisionRecord[] = [];
      let stoppedAt: { changeId: string; reason: string } | undefined;
      let mutated = false;
      try {
        for (const changeId of changeIds) {
          const outcome = this.applyOneApproval(docId, session, byId, listed, ownAuthors, changeId, { skipAlreadyApproved: true });
          if (!outcome.ok) {
            stoppedAt = { changeId, reason: outcome.reason };
            break;
          }
          approvedCount += 1;
          approvedChangeIds.push(...outcome.changeIds);
          if (this.lawyerTasks.recordChangeOutcomes(docId, outcome.changeIds, 'accepted')) {
            mutated = true;
          }
          if (outcome.decision) {
            decisions.push(outcome.decision);
            mutated = true;
          }
        }
      } finally {
        // An approval that is already in memory reaches session.json even when a later one throws (the single-change
        // loop saved after every approval).
        if (mutated) this.persistSession(session);
      }
      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      const decisionMessage = stoppedAt
        ? stoppedAt.reason
        : approvedCount === 1
          ? 'Przyjęto zmianę. W wersji dla klienta będzie widoczna jako Twoja zmiana śledzona; w wersji czystej zostanie wprowadzona do tekstu.'
          : '';
      return {
        approvedCount,
        requestedCount: changeIds.length,
        approvedChangeIds: [...new Set(approvedChangeIds)],
        decisions,
        ...(stoppedAt ? { stoppedAt } : {}),
        decisionMessage,
        model,
        snapshot,
        audit,
      };
    });
  }

  async acceptAllChanges(docId: string, onlyAuthor?: string) {
    const { count, ...result } = await this.resolveChangesByAuthor(docId, 'accept', onlyAuthor);
    return { ...result, acceptedCount: count };
  }

  async rejectAllChanges(docId: string, author: string) {
    if (!author.trim()) throw new Error('Wybierz autora zmian do zbiorczego odrzucenia.');
    const { count, ...result } = await this.resolveChangesByAuthor(docId, 'reject', author);
    return { ...result, rejectedCount: count };
  }

  private async resolveChangesByAuthor(
    docId: string,
    action: 'accept' | 'reject',
    onlyAuthor?: string
  ) {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      this.readSidecar(model.sessionPath);
      const beforeSnap = await this.snapshotOf(session, 'none');
      const beforeBytes = session.lastGoodBytes;
      // Only the changes this bulk decision may resolve need keys (see resolveChange).
      const targetChangeIds = beforeSnap.trackedChanges
        .filter((change) => !onlyAuthor || change.author === onlyAuthor)
        .map((change) => change.changeId);
      const keysByChange = session.foreignChangeKeysByChange
        ? session.foreignChangeKeysByChange(targetChangeIds)
        : new Map(targetChangeIds.map((changeId) => [changeId, session.foreignChangeKeys([changeId])]));
      const { targets, changeIds, flaggedChangeIds } = await this.guarded(session, () =>
        session.resolveChangesByAuthor(action, onlyAuthor, beforeSnap.trackedChanges, this.defaultAuthor));
      let blocked: string | null = null;
      let committedIds = changeIds;
      if (changeIds.length > 0) {
        blocked = await this.commitSession(session, changeIds.flatMap((id) => keysByChange.get(id) ?? []));
      }
      if (blocked) {
        // The guard refused the batch as a whole (the session is back on its last good bytes). One change it cannot exempt
        // (e.g. a comment of the other side inside her own insertion, or a paragraph mark merging into a paragraph with a
        // foreign comment) must not stop the rest: find the refused ones by halving the list (decideInGroups) and decide each
        // of them like the single "Odrzuć"/"Przyjmij" does; every save keeps its guard, and the refused ones stay open. Inline
        // changes go before paragraph marks, so a merged paragraph never coalesces adjacent same-author inline revisions.
        committedIds = [];
        const engineDecided = new Set(changeIds);
        const listed = beforeSnap.trackedChanges.filter((change) => (!onlyAuthor || change.author === onlyAuthor)
          && !change.changeId.startsWith('pkg:') && isChangeActionAvailable(change, action));
        const order = listed.some((change) => engineDecided.has(change.changeId))
          ? listed.filter((change) => engineDecided.has(change.changeId))
          : listed;
        const isParagraphMark = (change: TrackedChangeSummary) =>
          change.oldText === '' && change.newText === '' && /^part:word\/document\.xml:w:(?:ins|del):\d+$/.test(change.changeId);
        const ordered = [...order.filter((change) => !isParagraphMark(change)), ...order.filter(isParagraphMark)];
        const keyIndex = this.foreignKeyIndexFor(session, beforeSnap.trackedChanges, ordered);
        const progress: GroupProgress = { committedIds, lastRefusal: blocked };
        // The whole batch was refused, so start from its halves (bisection): a group that passes the guard is committed in
        // one save; a refused group is split again; a single change is decided exactly as the single button does.
        await this.decideInGroups(session, beforeSnap.trackedChanges, keyIndex, ordered, action, progress);
        const lastRefusal = progress.lastRefusal;
        blocked = committedIds.length ? null : lastRefusal;
      }
      const count = committedIds.length;
      const listedCount = targets.length;
      const resolved = new Set(committedIds);
      const unresolved = targets.filter(({ changeId }) => !resolved.has(changeId))
        .map(({ changeId, locationLabel }) => ({ changeId, locationLabel }));
      const locations = [...new Set(unresolved.map(({ locationLabel }) => locationLabel))].sort();
      const accepted = action === 'accept';
      const countMessage = `Liczba ${accepted ? 'przyjętych' : 'odrzuconych'} zmian: ${count} z ${listedCount}.`;
      const places = locations.length === 1 ? 'Miejsce' : 'Miejsca';
      const retained = count > 0 && !blocked
        ? await retainedCommentsAfterTextRemoval(beforeBytes, session.lastGoodBytes, this.ownAuthors(docId))
        : [];
      const retainedNote = LexDocxHubService.formatRetainedCommentsNote(retained, 'bulk');
      // Logged as written (anchor ids for the agent). The window gets the same sentence with "akapit N".
      const baseDecisionMessage = blocked
        ? blocked
        : flaggedChangeIds.length
          ? `Nie przyjęto żadnej zmiany. Liczba zmian oznaczonych jako „do sprawdzenia”, które trzeba rozstrzygnąć pojedynczo: ${flaggedChangeIds.length}.`
        : unresolved.length
          ? `${countMessage} Liczba nierozstrzygniętych zmian: ${unresolved.length}. ${places}: ${locations.join(', ')}.`
          : countMessage;
      const rawDecisionMessage = [baseDecisionMessage, retainedNote].filter(Boolean).join(' ');

      let decision: LawyerDecisionRecord | undefined;
      if (count > 0 && !blocked) {
        const approvedNow = this.approvedChanges.get(docId);
        if (approvedNow) for (const id of committedIds) approvedNow.delete(id);
        this.lawyerTasks.recordChangeOutcomes(docId, committedIds, accepted ? 'accepted' : 'rejected');
        decision = this.appendDecision(docId, {
          decidedBy: this.defaultAuthor,
          action: accepted ? 'accept_all_by_author' : 'reject_all_by_author',
          targetAuthor: onlyAuthor || 'Wszyscy autorzy',
          count,
          changeIds: committedIds,
        });
        this.appendLog(docId, {
          tool: accepted ? 'accept_all_changes' : 'reject_all_changes',
          status: 'applied',
          summary: rawDecisionMessage,
          decision,
        });
        this.persistSession(session);
      }

      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      const anchorIds = snapshot.anchors.map((anchor) => anchor.anchorId);
      const decisionMessage = humanizeLawyerMessage(rawDecisionMessage, anchorIds);
      const retainedCommentsNote = retainedNote ? humanizeLawyerMessage(retainedNote, anchorIds) : undefined;
      return { count, listedCount, unresolved, decision, decisionMessage, ...(retainedCommentsNote ? { retainedCommentsNote } : {}), model, snapshot, audit };
    });
  }

  async resolveCommentThread(
    docId: string,
    commentId: string,
    resolved: boolean
  ): Promise<{ model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      // A resolution that throws returns the engine to its last good bytes (guarded) before the error goes on.
      if (await this.guarded(session, async () => session.setCommentResolved(commentId, resolved))) {
        const blocked = await this.commitSession(session, []);
        if (blocked) throw new ForeignInvariantError(blocked);
      }
      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      return { model, snapshot, audit };
    });
  }

  /**
   * R4h A: matches the comments of the package with the identities the hub holds (see CommentIdentity), gives a new identity
   * to every comment that none of them fits, and forgets identities that no mark depends on. Returns the identity of every
   * comment by its number in the package, and the identities that were found.
   */
  private async reconcileIdentities(docId: string, bytes: Uint8Array): Promise<{ byWid: Map<string, CommentIdentity>; found: Set<string> }> {
    const records = await listCommentRecords(bytes);
    const hash = (text: string) => crypto.createHash('sha256').update(text).digest('hex').slice(0, 24);
    const known = this.identities.get(docId) ?? [];
    const taken = new Set<CommentIdentity>();
    const byWid = new Map<string, CommentIdentity>();
    const unmatched = records.map((record) => ({ record, wid: record.id.replace(/^c_/, ''), textHash: hash(record.text) }));
    const claim = (entry: typeof unmatched[number], identity: CommentIdentity) => {
      taken.add(identity);
      identity.wid = entry.wid;
      identity.author = entry.record.author;
      identity.textHash = entry.textHash;
      if (entry.record.durableId) identity.durableId = entry.record.durableId;
      if (entry.record.paraIds.length > 0) identity.paraIds = entry.record.paraIds;
      identity.preview = entry.record.text.slice(0, 60);
      byWid.set(entry.wid, identity);
    };
    // R4j: the identity of a comment is its w14:paraId (unique in the package, below 0x80000000) and nothing else: no inference from
    // the number, the author or the text, which a save can swap, copy or edit. A comment without a usable paraId has no identity.
    // An identity whose paraId is now on a comment of another author, repeated, or gone, is not found: a mark or a selection that
    // depended on it fails closed, and it is never given to another comment.
    for (const entry of unmatched) {
      if (entry.record.paraIds.length === 0) continue;
      const identity = known.find((candidate) => candidate.paraIds?.some((paraId) => entry.record.paraIds.includes(paraId)));
      if (identity) {
        if (!taken.has(identity) && identity.author === entry.record.author) claim(entry, identity);
        continue;
      }
      const created: CommentIdentity = { id: `cm_${crypto.randomBytes(6).toString('hex')}`, wid: entry.wid, author: entry.record.author, textHash: entry.textHash, paraIds: entry.record.paraIds };
      known.push(created);
      claim(entry, created);
    }
    const marks = this.internalComments.get(docId) ?? [];
    const referenced = new Set(marks.map((mark) => mark.commentId));
    for (const linkedId of this.lawyerTasks.referencedCommentIds(docId)) referenced.add(linkedId);
    this.identities.set(docId, known.filter((identity) => taken.has(identity) || referenced.has(identity.id)));
    const found = new Set([...taken].map((identity) => identity.id));
    this.foundIdentities.set(docId, found);
    return { byWid, found };
  }

  /** R4i: the marks "internal" whose comment is not in the file any more (they block the redline export until the lawyer decides). */
  private lostMarksOf(docId: string): Array<{ stableId: string; preview: string }> {
    const found = this.foundIdentities.get(docId) ?? new Set<string>();
    const known = this.identities.get(docId) ?? [];
    return (this.internalComments.get(docId) ?? [])
      .filter((mark) => !found.has(mark.commentId))
      .map((mark) => ({ stableId: mark.commentId, preview: known.find((identity) => identity.id === mark.commentId)?.preview ?? '' }));
  }

  /** R4h A: the comments of the snapshot with their identity, the mark "internal" and (for the assistant) the fingerprint of the thread. */
  private async decorateComments(session: EngineSession, comments: CommentThread[]): Promise<CommentThread[]> {
    const docId = session.projection.docId;
    if (comments.length === 0) {
      this.foundIdentities.set(docId, new Set());
      return comments;
    }
    let byWid = new Map<string, CommentIdentity>();
    const fingerprints = new Map<string, string>();
    try {
      byWid = (await this.reconcileIdentities(docId, session.lastGoodBytes)).byWid;
      for (const thread of await listAssistantThreads(session.lastGoodBytes)) fingerprints.set(thread.id, thread.fingerprint);
    } catch {
      return comments;
    }
    const marked = new Set((this.internalComments.get(docId) ?? []).map((mark) => mark.commentId));
    const describe = (item: { id: string; ooxmlId?: string }) => {
      const wid = item.ooxmlId ?? item.id.replace(/^c_/, '');
      const identity = byWid.get(wid);
      const fingerprint = fingerprints.get(`c_${wid}`);
      return { ...(identity ? { stableId: identity.id } : {}), ...(fingerprint ? { fingerprint } : {}), identity };
    };
    return comments.map((thread) => {
      const { identity, ...extra } = describe(thread);
      return {
        ...thread, ...extra, ...(identity && marked.has(identity.id) ? { internal: true } : {}),
        replies: thread.replies.map((reply) => { const { identity: _unused, ...replyExtra } = describe(reply); return { ...reply, ...replyExtra }; }),
      };
    });
  }

  /**
   * The id a comment has in the package (`c_` and its w:id) for the id the window shows. The two differ for a comment the
   * assistant just wrote with the older engine; the number is assigned when the working copy is serialised. An unknown id stays as it is.
   */
  private byteCommentId(session: EngineSession, id: string): string {
    const model = session.projection;
    const found = [...model.comments, ...model.comments.flatMap((thread) => thread.replies)].find((comment) => comment.id === id);
    return found?.ooxmlId ? `c_${found.ooxmlId}` : id;
  }

  /**
   * R4g D9: deletes a whole thread of the assistant (its comment and every reply, whoever wrote it) from the working copy.
   * The hub states the numbers and deletes only on the lawyer's confirmation; a session log entry records it.
   */
  async deleteAssistantCommentThread(
    docId: string,
    commentId: string,
    confirm: boolean,
  ): Promise<{ removedComments: number; removedRepliesByOthers: number; model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      const bytes = await session.serialize();
      const { byWid } = await this.reconcileIdentities(docId, bytes);
      const byStable = [...byWid.values()].find((candidate) => candidate.id === commentId);
      const wanted = byStable ? `c_${byStable.wid}` : this.byteCommentId(session, commentId);
      const thread = (await listAssistantThreads(bytes)).find((candidate) => candidate.id === wanted);
      if (!thread) throw new Error(`Nie ma komentarza Asystenta o identyfikatorze ${commentId}.`);
      if (confirm !== true) {
        throw new Error(`Usunięcie wątku komentarzy Asystenta: liczba komentarzy: ${thread.comments + thread.repliesByOthers}, w tym odpowiedzi innych autorów: ${thread.repliesByOthers}. Potwierdź usunięcie.`);
      }
      const left = await excludeAssistantComments(bytes, 'Asystent', { only: new Set([wanted]) });
      await assertWellFormedDocxXml(Buffer.from(left.buffer), Buffer.from(session.lastGoodBytes));
      const next = await this.openSession(left.buffer, {
        docId, fileName: model.fileName, originalPath: model.originalPath, workingPath: model.workingPath,
        sessionPath: model.sessionPath, originalSha256: model.originalSha256, mode: model.mode,
        docRevision: model.docRevision, lastCheckpointAt: model.lastCheckpointAt,
      });
      next.restorePersisted({ docRevision: model.docRevision + 1, mode: model.mode, metadata: session.exportMetadata() });
      this.sessions.set(docId, next);
      try {
        await this.writeVerifiedCopy(docId, next, []);
      } catch (error) {
        this.sessions.set(docId, session);
        throw error;
      }
      // The identities of the deleted comments go with them, so a comment written later cannot take them over.
      const gone = new Set(thread.memberIds.map((id) => byWid.get(id.replace(/^c_/, ''))?.id).filter((id): id is string => Boolean(id)));
      this.internalComments.set(docId, (this.internalComments.get(docId) ?? []).filter((mark) => !gone.has(mark.commentId)));
      this.identities.set(docId, (this.identities.get(docId) ?? []).filter((identity) => !gone.has(identity.id)));
      this.appendLog(docId, {
        tool: 'delete_comment_thread',
        status: 'applied',
        summary: `Usunięto wątek komentarzy Asystenta ${commentId}: liczba komentarzy: ${left.removed}, w tym odpowiedzi innych autorów: ${left.removed - left.removedAssistant}.`,
      });
      this.persistSession(next);
      const snapshot = await this.snapshotOf(next);
      const audit = this.auditFor(docId, next.projection);
      this.audits.set(docId, audit);
      this.emitState(docId, next.projection, snapshot, audit);
      return { removedComments: left.removed, removedRepliesByOthers: left.removed - left.removedAssistant, model: next.projection, snapshot, audit };
    });
  }

  /**
   * R4g B5: the lawyer marks a comment of their own internal (or takes the mark off). Only the session file changes; the
   * docx does not, and the comment stays in the working copy. The exports for the other side leave it out.
   */
  async setCommentInternal(
    docId: string,
    commentId: string,
    internal: boolean,
  ): Promise<{ model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport }> {
    if (typeof internal !== 'boolean') throw new Error('Pole internal musi być wartością logiczną (true lub false).');
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;
      const bytes = await session.serialize();
      const { byWid, found } = await this.reconcileIdentities(docId, bytes);
      // R4i: a mark whose comment is not in the file is taken off by its own identifier (only the lawyer decides; nothing is moved).
      const lostMark = (this.internalComments.get(docId) ?? []).find((mark) => mark.commentId === commentId && !found.has(mark.commentId));
      if (lostMark && !internal) {
        this.internalComments.set(docId, (this.internalComments.get(docId) ?? []).filter((mark) => mark !== lostMark));
        this.identities.set(docId, (this.identities.get(docId) ?? []).filter((candidate) => candidate.id !== commentId || found.has(candidate.id)));
        this.exportInfoCache.delete(session);
        this.appendLog(docId, { tool: 'mark_comment_internal', status: 'applied', summary: `Zdjęto oznaczenie „wewnętrzny” z komentarza, którego nie odnaleziono w pliku (${commentId}).` });
        this.persistSession(session);
        const snapshot = await this.snapshotOf(session);
        const audit = this.auditFor(docId, model);
        this.audits.set(docId, audit);
        this.emitState(docId, model, snapshot, audit);
        return { model, snapshot, audit };
      }
      const identity = [...byWid.values()].find((candidate) => candidate.id === commentId) ?? byWid.get(this.byteCommentId(session, commentId).replace(/^c_/, ''));
      if (!identity) throw new Error(`Nie ma komentarza o identyfikatorze ${commentId}.`);
      if (!this.ownAuthors(docId).has(identity.author) || identity.author === 'Asystent') {
        throw new Error('Tylko własne komentarze prawnika można oznaczyć jako wewnętrzne; komentarze Asystenta są wewnętrzne domyślnie, a cudzych komentarzy nie zmieniamy.');
      }
      const others = (this.internalComments.get(docId) ?? []).filter((mark) => mark.commentId !== identity.id);
      this.internalComments.set(docId, internal ? [...others, { commentId: identity.id }] : others);
      this.exportInfoCache.delete(session);
      this.appendLog(docId, {
        tool: 'mark_comment_internal',
        status: 'applied',
        summary: internal ? `Oznaczono komentarz ${commentId} jako wewnętrzny: nie trafi do wersji dla drugiej strony.` : `Zdjęto oznaczenie „wewnętrzny” z komentarza ${commentId}.`,
      });
      this.persistSession(session);
      const snapshot = await this.snapshotOf(session);
      const prevOrphanOpt = this.audits.get(docId)?.includeOrphanSpaces === true;
      const audit = this.auditFor(
        docId,
        model,
        undefined,
        prevOrphanOpt ? { includeOrphanSpaces: true } : undefined,
      );
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      return { model, snapshot, audit };
    });
  }

  /**
   * Zadania dla Asystenta (1A): updates the live selection/caret of one editing window in RAM only (never persisted).
   */
  setWindowSelection(docId: string, windowId: string, selection: unknown): void {
    this.lawyerTasks.setSelection(docId, windowId, selection);
  }

  /**
   * Zadania dla Asystenta (1A): drops any live selection belonging to a window that disconnected or changed document.
   */
  clearWindowSelection(windowId: string): void {
    this.lawyerTasks.clearWindow(windowId);
  }

  /**
   * Full snapshot for the browser window (`GET /api/documents/active`), keeping all lawyer tasks (`open`, `proposed`,
   * `done`) and omitting MCP-only fields (`lawyerSelection`, `lawyerInstructionsNote`).
   */
  async getActiveSnapshot(docId: string): Promise<DocumentSnapshot | null> {
    const session = this.sessions.get(docId);
    if (!session) return null;
    const snapshot = await this.snapshotOf(session, 'full');
    const storyAnchors = await this.storyAnchorsOf(session);
    return {
      ...snapshot,
      ...(storyAnchors.length > 0 ? { storyAnchors } : {}),
      trackedChanges: snapshot.trackedChanges.map((change) => ({
        ...change,
        verificationDisplay: change.verifications.map(formatVerificationDisplay),
      })),
      comments: snapshot.comments.map((comment) => ({
        ...comment,
        verificationDisplay: comment.verifications?.map(formatVerificationDisplay),
        replies: comment.replies.map((reply) => ({
          ...reply,
          verificationDisplay: reply.verifications?.map(formatVerificationDisplay),
        })),
      })),
    };
  }

  private humanTaskPlace(snapshot: Pick<DocumentSnapshot, 'anchors'>, rawLabel?: string): string {
    const label = (rawLabel ?? '').trim();
    if (!label) return 'dokument';
    const anchorIds = snapshot.anchors.map((anchor) => anchor.anchorId);
    return humanizeLawyerMessage(label, anchorIds);
  }

  /** Zadania dla Asystenta (1B): adds a private task to X.asystent.session.json without modifying any .docx file. */
  async createLawyerInstruction(
    docId: string,
    input: { instruction?: unknown; anchor?: unknown },
  ): Promise<{ task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[] }> {
    return this.withWindowsFlushed(docId, () =>
      this.enqueueForDoc(docId, async () => {
        const session = this.sessions.get(docId);
        if (!session) throw new DocumentNotFoundError(docId);
        const snapshot = await this.snapshotOf(session, 'none');
        const { created, views } = this.lawyerTasks.create(
          docId,
          input,
          snapshot,
          this.paragraphIdLedgers.get(docId),
        );
        const createdView = views.find((view) => view.id === created.id)!;
        const place = this.humanTaskPlace(snapshot, createdView.locationLabel || created.locationLabelAtPin);
        // Privacy guard: NEVER log instruction text, quote text, or internal `li_` ids in session logs.
        this.appendLog(docId, {
          tool: 'lawyer_task',
          status: 'applied',
          ...(createdView.anchorId ? { anchorId: createdView.anchorId } : {}),
          summary: `Dodano zadanie dla Asystenta #${created.seq} (${place}).`,
        });
        this.persistSession(session);
        this.emit({ type: 'doc:instructions', docId, payload: { lawyerInstructions: views } });
        return { task: createdView, lawyerInstructions: views };
      }),
    );
  }

  /** Zadania dla Asystenta (1B): edits text, marks done/reopened, or re-pins anchor of a private task. */
  async updateLawyerInstruction(
    docId: string,
    id: string,
    patch: { instruction?: unknown; done?: unknown; anchor?: unknown; expectedUpdatedAt?: unknown },
  ): Promise<{ task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[] }> {
    const run = () =>
      this.enqueueForDoc(docId, async () => {
        const session = this.sessions.get(docId);
        if (!session) throw new DocumentNotFoundError(docId);
        const snapshot = await this.snapshotOf(session, 'none');
        const { updated, views } = this.lawyerTasks.update(
          docId,
          id,
          patch,
          snapshot,
          this.paragraphIdLedgers.get(docId),
        );
        const updatedView = views.find((view) => view.id === updated.id)!;
        const actionLabel =
          patch.done === true
            ? 'Oznaczono jako zrobione'
            : patch.done === false
              ? 'Wznowiono'
              : patch.anchor !== undefined
                ? 'Przypięto ponownie'
                : 'Zaktualizowano';
        const place = this.humanTaskPlace(snapshot, updatedView.locationLabel || updated.locationLabelAtPin);
        // Privacy guard: NEVER log instruction text, quote text, or internal `li_` ids in session logs.
        this.appendLog(docId, {
          tool: 'lawyer_task',
          status: 'applied',
          ...(updatedView.anchorId ? { anchorId: updatedView.anchorId } : {}),
          summary: `${actionLabel} zadanie dla Asystenta #${updated.seq} (${place}).`,
        });
        this.persistSession(session);
        this.emit({ type: 'doc:instructions', docId, payload: { lawyerInstructions: views } });
        return { task: updatedView, lawyerInstructions: views };
      });
    return patch.anchor !== undefined ? this.withWindowsFlushed(docId, run) : run();
  }

  /** Zadania dla Asystenta (1B): deletes one private task from X.asystent.session.json. */
  async deleteLawyerInstruction(
    docId: string,
    id: string,
  ): Promise<{ removedId: string; lawyerInstructions: LawyerInstructionView[] }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new DocumentNotFoundError(docId);
      const snapshot = await this.snapshotOf(session, 'none');
      const { removed, views } = this.lawyerTasks.remove(
        docId,
        id,
        snapshot,
        this.paragraphIdLedgers.get(docId),
      );
      const place = this.humanTaskPlace(snapshot, removed.locationLabelAtPin);
      this.appendLog(docId, {
        tool: 'lawyer_task',
        status: 'applied',
        summary: `Usunięto zadanie dla Asystenta #${removed.seq} (${place}).`,
      });
      this.persistSession(session);
      this.emit({ type: 'doc:instructions', docId, payload: { lawyerInstructions: views } });
      return { removedId: removed.id, lawyerInstructions: views };
    });
  }

  /** Zadania dla Asystenta (1B): restores a recently deleted task verbatim (same id, seq, links, done state). */
  async restoreLawyerInstruction(
    docId: string,
    id: string,
  ): Promise<{ task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[] }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new DocumentNotFoundError(docId);
      const snapshot = await this.snapshotOf(session, 'none');
      const { restored, views } = this.lawyerTasks.restore(
        docId,
        id,
        snapshot,
        this.paragraphIdLedgers.get(docId),
      );
      const restoredView = views.find((view) => view.id === restored.id)!;
      const place = this.humanTaskPlace(snapshot, restoredView.locationLabel || restored.locationLabelAtPin);
      this.appendLog(docId, {
        tool: 'lawyer_task',
        status: 'applied',
        ...(restoredView.anchorId ? { anchorId: restoredView.anchorId } : {}),
        summary: `Przywrócono zadanie dla Asystenta #${restored.seq} (${place}).`,
      });
      this.persistSession(session);
      this.emit({ type: 'doc:instructions', docId, payload: { lawyerInstructions: views } });
      return { task: restoredView, lawyerInstructions: views };
    });
  }

  private emitTaskListenersStatus(): void {
    this.emit({
      type: 'tasks:listeners',
      payload: this.getTaskListenersEvent(),
    });
  }

  /** Payload of the `tasks:listeners` WebSocket event (additive: `claudeHookConnected`, `claudeHookListenerCount`). */
  getTaskListenersEvent(docId?: string): {
    count: number;
    waitForTasksCount: number;
    t3Bound: boolean;
    t3ThreadId?: string;
    claudeHookConnected: boolean;
    claudeHookListenerCount: number;
  } {
    const status = this.getTaskListenerStatus(docId);
    return {
      count: status.listenerCount,
      waitForTasksCount: status.waitForTasksCount,
      t3Bound: status.t3Bound,
      ...(status.t3ThreadId ? { t3ThreadId: status.t3ThreadId } : {}),
      claudeHookConnected: status.claudeHookConnected,
      claudeHookListenerCount: status.claudeHookListenerCount,
    };
  }

  /** Zadania dla Asystenta: number of ready push targets (`--wait-for-tasks`/Claude hook waiters + bound T3 Code thread). */
  getTaskListenerCount(docId?: string): number {
    return this.lawyerTasks.getListenerCount(docId) + (this.t3Bridge.isBound() ? 1 : 0);
  }

  /** Zadania dla Asystenta: detailed push-channel status (waiters + Claude Code hook + idle-safe T3 Code thread). */
  getTaskListenerStatus(docId?: string): {
    listenerCount: number;
    waitForTasksCount: number;
    t3Bound: boolean;
    t3ThreadId?: string;
    claudeHookConnected: boolean;
    claudeHookListenerCount: number;
    lastDispatchSeq: number;
  } {
    const waitForTasksCount = this.lawyerTasks.getListenerCount(docId);
    const target = this.t3Bridge.getTarget();
    const t3Bound = target !== null;
    const claudeHookListenerCount = this.lawyerTasks.getClaudeHookListenerCount(docId);
    return {
      listenerCount: waitForTasksCount + (t3Bound ? 1 : 0),
      waitForTasksCount,
      t3Bound,
      ...(target ? { t3ThreadId: target.threadId } : {}),
      claudeHookConnected: claudeHookListenerCount > 0,
      claudeHookListenerCount,
      lastDispatchSeq: this.lawyerTasks.getLastDispatchSeq(),
    };
  }

  /** Binds a local T3 Code thread for idle-safe `t3 thread send` wakeups (never stored in .session.json). */
  bindT3Thread(input: { threadId?: unknown; cliPath?: unknown; baseDir?: unknown }): T3ThreadTarget {
    try {
      const target = this.t3Bridge.bind(input);
      this.emitTaskListenersStatus();
      return target;
    } catch (err) {
      throw new LawyerTaskValidationError(err instanceof Error ? err.message : 'Nieprawidłowa konfiguracja wątku T3 Code.');
    }
  }

  /** Unbinds the active T3 Code thread target. */
  unbindT3Thread(): boolean {
    const removed = this.t3Bridge.unbind();
    if (removed) this.emitTaskListenersStatus();
    return removed;
  }

  getT3ThreadTarget(): T3ThreadTarget | null {
    return this.t3Bridge.getTarget();
  }

  /** Zadania dla Asystenta: latest RAM-only dispatch sequence number. */
  getLastTaskDispatchSeq(): number {
    return this.lawyerTasks.getLastDispatchSeq();
  }

  /** Zadania dla Asystenta: parks a long-poll watcher until the lawyer clicks "Wyślij do Asystenta" (or timeout/abort). */
  waitForTaskDispatch(options: {
    docId?: string;
    afterSeq?: number;
    watcherId?: string;
    client?: 'wait' | 'claude-code';
    timeoutMs?: number;
    signal?: AbortSignal;
  }): Promise<import('../core/types').TaskDispatchEvent | null> {
    if (this.closed) return Promise.resolve(null);
    return this.lawyerTasks.waitForDispatch({
      ...options,
      onCountChange: () => {
        this.emitTaskListenersStatus();
      },
    });
  }

  /**
   * Zadania dla Asystenta: flushes open browser edits and wakes attached `--wait-for-tasks` watchers or,
   * when no blocking watcher is parked, dispatches an idle-safe pointer via `t3 thread send`.
   */
  async dispatchLawyerInstructions(
    docId: string,
    mode: 'manual' | 'auto' = 'manual',
    taskIds?: readonly string[],
  ): Promise<{
    dispatchSeq: number;
    listenerCount: number;
    deliveredCount: number;
    deliveredVia: 'wait' | 't3' | 'none';
    deliveryError?: string;
    taskCount: number;
    dispatchedAt: string;
  }> {
    return this.withWindowsFlushed(docId, () =>
      this.enqueueForDoc(docId, async () => {
        const session = this.sessions.get(docId);
        if (!session) throw new DocumentNotFoundError(docId);
        const snapshot = await this.snapshotOf(session, 'none');
        const filterSet = Array.isArray(taskIds) && taskIds.length > 0
          ? new Set(taskIds.filter((id): id is string => typeof id === 'string' && id.trim().length > 0))
          : null;
        const openTasks = (snapshot.lawyerInstructions ?? []).filter(
          (task) => task.status === 'open' && (!filterSet || filterSet.has(task.id)),
        );
        if (openTasks.length === 0) {
          throw new LawyerTaskValidationError('Brak otwartych zadań dla Asystenta do wysłania.');
        }
        const listenerCount = this.getTaskListenerCount(docId);
        const selection = this.lawyerTasks.getActiveSelection(docId, snapshot.anchors);
        const { event, deliveredCount: waitDeliveredCount } = this.lawyerTasks.dispatch(
          {
            docId,
            fileName: session.projection.fileName,
            docRevision: session.projection.docRevision,
            mode,
            tasks: openTasks,
            ...(selection ? { selection } : {}),
          },
          () => {
            this.emitTaskListenersStatus();
          },
        );
        let deliveredCount = waitDeliveredCount;
        let deliveredVia: 'wait' | 't3' | 'none' = waitDeliveredCount > 0 ? 'wait' : 'none';
        let deliveryError: string | undefined;
        if (waitDeliveredCount === 0 && this.t3Bridge.isBound()) {
          const t3Out = await this.t3Bridge.sendDispatch(event);
          if (t3Out.delivered) {
            deliveredCount = 1;
            deliveredVia = 't3';
          } else {
            deliveryError = t3Out.error;
          }
        }
        // Privacy guard: NEVER log instruction text, quote text, or internal `li_` ids in session logs.
        this.appendLog(docId, {
          tool: 'lawyer_task',
          status: 'applied',
          summary: `Wysłano zadania dla Asystenta (liczba: ${openTasks.length}).`,
        });
        this.persistSession(session);
        return {
          dispatchSeq: event.dispatchSeq,
          listenerCount,
          deliveredCount,
          deliveredVia,
          ...(deliveryError ? { deliveryError } : {}),
          taskCount: openTasks.length,
          dispatchedAt: event.dispatchedAt,
        };
      }),
    );
  }

  /** Zadania dla Asystenta (1B): clears all completed (`done`) private tasks. */
  async clearDoneLawyerInstructions(
    docId: string,
  ): Promise<{ removedCount: number; lawyerInstructions: LawyerInstructionView[] }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new DocumentNotFoundError(docId);
      const snapshot = await this.snapshotOf(session, 'none');
      const { removedCount, views } = this.lawyerTasks.clearDone(
        docId,
        snapshot,
        this.paragraphIdLedgers.get(docId),
      );
      if (removedCount > 0) {
        this.appendLog(docId, {
          tool: 'lawyer_task',
          status: 'applied',
          summary: `Usunięto zrobione zadania dla Asystenta (liczba: ${removedCount}).`,
        });
        this.persistSession(session);
        this.emit({ type: 'doc:instructions', docId, payload: { lawyerInstructions: views } });
      }
      return { removedCount, lawyerInstructions: views };
    });
  }

  private resolveLinkedCommentId(snapshot: Pick<DocumentSnapshot, 'comments'>, commentId: string): string {
    for (const thread of snapshot.comments) {
      if (thread.id === commentId || thread.stableId === commentId) return thread.stableId ?? thread.id;
      for (const reply of thread.replies) {
        if (reply.id === commentId || reply.stableId === commentId) return thread.stableId ?? thread.id;
      }
    }
    return commentId;
  }

  /**
   * R-WC5 (G4): lawyer explicitly confirms (or revokes) an author alias (e.g. "WordCraft User",
   * "Author", or a variant of the lawyer's name) as their own author for this document.
   * Persisted additively in X.asystent.session.json (`confirmedAuthorAliases`). Never runs silently.
   */
  async setAuthorAlias(
    docId: string,
    alias: string,
    treatAsOwn = true,
  ): Promise<{
    docId: string;
    alias: string;
    treatAsOwn: boolean;
    confirmedAuthorAliases: string[];
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  }> {
    if (typeof alias !== 'string' || !alias.trim()) {
      throw new Error('Podaj nazwę aliasu autora.');
    }
    if (typeof treatAsOwn !== 'boolean') {
      throw new Error('Pole treatAsOwn musi być wartością logiczną (true lub false).');
    }
    const illegal = findXmlIllegalCharacter(alias);
    if (illegal) throw new Error(authorIllegalCharacterMessage(illegal));
    if (isAssistantName(alias)) {
      throw new Error('Nazwy „Asystent” nie można dodać jako aliasu własnego autora — zmiany Asystenta są już obsługiwane osobno.');
    }
    if (alias === this.defaultAuthor) {
      throw new Error(`Nazwa „${this.defaultAuthor}” jest już głównym nazwiskiem prawnika w tej sesji.`);
    }

    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new DocumentNotFoundError(docId);
      const model = session.projection;
      const current = this.confirmedAliasesOf(docId);

      if (treatAsOwn && !current.includes(alias)) {
        const snap = await this.snapshotOf(session, 'none');
        const presentAuthors = new Set<string>();
        for (const ch of snap.trackedChanges) presentAuthors.add(ch.author);
        for (const thread of snap.comments) {
          presentAuthors.add(thread.author);
          for (const reply of thread.replies) presentAuthors.add(reply.author);
        }
        if (!presentAuthors.has(alias)) {
          throw new Error(`Nie znaleziono w dokumencie otwartych zmian ani komentarzy autora „${alias}”.`);
        }
      }

      const next = treatAsOwn
        ? Array.from(new Set([...current, alias]))
        : current.filter((item) => item !== alias);
      if (next.length > 0) this.confirmedAuthorAliases.set(docId, next);
      else this.confirmedAuthorAliases.delete(docId);

      this.exportInfoCache.delete(session);
      this.latestExports.delete(`${docId}:clean`);
      this.latestExports.delete(`${docId}:redline`);
      this.latestExports.delete(`${docId}:pdf`);

      this.appendLog(docId, {
        tool: 'confirm_author_alias',
        status: 'applied',
        summary: treatAsOwn
          ? `Potwierdzono alias „${alias}” jako własnego autora („${this.defaultAuthor}”) w tym dokumencie.`
          : `Cofnięto potwierdzenie aliasu „${alias}” jako własnego autora w tym dokumencie.`,
      });
      this.persistSession(session);

      const snapshot = await this.snapshotOf(session, 'full');
      const audit = this.auditFor(docId, model);
      this.audits.set(docId, audit);
      this.emitState(docId, model, snapshot, audit);
      return {
        docId,
        alias,
        treatAsOwn,
        confirmedAuthorAliases: next,
        model,
        snapshot,
        audit,
      };
    });
  }

  /**
   * Everything an export does up to the moment the file is written: the checks of the name and of the other
   * authors' changes, the bytes, the author swap, the leak scan, the XML check and the guard of the other authors'
   * elements. The export writes what this returns; the lists of what blocks an export (EKS-08) run this same
   * function in memory and keep its refusal, so a button is active exactly when the export succeeds.
   */
  private async prepareExport(
    session: EngineSession,
    mode: ExportMode,
    lawyerAuthor: string | undefined,
    options: ExportOptions,
    /** A trial export for the lists of blockers: the gate of the flags is the lawyer's to open, so a trial does not apply it. */
    trial = false,
    precomputed?: {
      snapshot?: DocumentSnapshot;
      serialized?: Uint8Array;
      hidden?: Awaited<ReturnType<typeof findHiddenText>>;
      assistantCommentCount?: number;
      canonicalNamespacesChecked?: boolean;
    },
  ): Promise<PreparedExport> {
    const model = session.projection;
    const docId = model.docId;
    this.readSidecar(model.sessionPath);
    const explicitAuthor = (lawyerAuthor ?? '').trim();
    if (!trial && !this.authorConfigured && !explicitAuthor) {
      throw new Error('Podaj swoje imię i nazwisko prawnika przed eksportem (nie ustawiono --author ani LEX_AUTHOR).');
    }
    if (!trial && !this.authorConfigured && explicitAuthor.toLowerCase() === 'prawnik') {
      throw new Error('Wpisz swoje prawdziwe imię i nazwisko prawnika (zamiast ogólnej etykiety „Prawnik”).');
    }
    const targetAuthor = explicitAuthor || this.defaultAuthor;

    // TC-12b: reuse a verified trial export prepared for the exact same revision, bytes, author, options and minute
    // so openDocument + exportForClient does not run a redundant full export pass when nothing changed.
    if (
      !trial &&
      options.assistantComments !== 'include' &&
      options.includeAssistantCommentIds === undefined &&
      options.hiddenText === undefined &&
      options.confirmFlaggedAcceptance !== true
    ) {
      const cacheEntry = this.exportInfoCache.get(session);
      const cached = cacheEntry && cacheEntry.revision === model.docRevision ? cacheEntry.prepared?.[mode] : undefined;
      if (
        cached &&
        !cached.hasHiddenText &&
        cached.prepared.flaggedChanges.length === 0 &&
        (cached.prepared.openFlagCount ?? 0) === 0 &&
        cached.sourceBytes === session.lastGoodBytes &&
        cached.originalBytes === this.originalBytes.get(docId) &&
        cached.targetAuthor === targetAuthor &&
        cached.minute === roundDateToMinuteIso() &&
        cached.internalKey === (this.internalComments.get(docId) ?? []).map((mark) => mark.commentId).sort().join('\u0000') &&
        cached.ownKey === [...this.ownAuthors(docId)].sort().join('\u0000') &&
        cached.aliasesKey === this.confirmedAliasesOf(docId).join('\u0000')
      ) {
        return cached.prepared;
      }
    }

    // R4c: names are read by the usual prefixes, so a package that binds a known namespace to another one is refused first
    // (the same refusal in the trial export that builds the lists, so the button is off for it).
    if (!precomputed?.canonicalNamespacesChecked) {
      await assertCanonicalNamespaces(session.lastGoodBytes);
    }

    if (isAssistantName(targetAuthor)) throw new Error(assistantExportNameMessage);
    const authorProblem = validateLawyerAuthorName(targetAuthor);
    if (authorProblem) throw new Error(authorProblem);
    {
      const own = this.ownAuthors(docId);
      const targetName = normaliseAuthorName(targetAuthor);
      if (!own.has(targetAuthor)) {
        const parts = await readForeignPackageParts(session.lastGoodBytes);
        const taken = collectForeignElements(parts, own).some((element) =>
          !element.unrecordedAuthor && !element.conflictingAuthors && normaliseAuthorName(element.author) === targetName);
        if (taken) {
          throw new Error('Nie można zapisać wersji dla klienta pod nazwiskiem innego autora tego dokumentu. Wpisz własne nazwisko.');
        }
      }
    }

    const flaggedChanges: PreparedExport['flaggedChanges'] = [];
    const ordinaryChanges: PreparedExport['ordinaryChanges'] = [];
    // PRD review pkt 1: Hard block on clean export (.final.docx) if ANY open foreign Track Change remains
    if (mode === 'clean') {
      const own = this.ownAuthors(docId);
      const snapshot = precomputed?.snapshot ?? await this.snapshotOf(session, 'none');
      const forLawyer = (message: string) => humanizeLawyerMessage(message, snapshot.anchors.map((anchor) => anchor.anchorId));
      const foreignChanges = snapshot.trackedChanges.filter(
        (c) => !own.has(c.author)
      );
      const unresolved = snapshot.trackedChanges.filter((change) =>
        change.resolutionMessage && isCleanExportBlockedByChange(change, this.defaultAuthor, own));
      const explained = [...new Set(unresolved.flatMap(({ resolutionMessage }) =>
        resolutionMessage && (resolutionMessage.includes('blokuje plik .final.docx') ||
          resolutionMessage.startsWith('Eksport czysty (.final.docx) jest zablokowany.')) ? [resolutionMessage] : []
      ))].sort();
      if (explained.length > 0) throw new Error(forLawyer(explained.join(' ')));
      const unresolvedLocations = [...new Set(unresolved.map((change) => change.locationLabel))].sort();
      const places = unresolvedLocations.length === 1 ? 'Miejsce' : 'Miejsca';
      const unresolvedMessage = `Liczba zmian, których TropWord nie może rozstrzygnąć: ${unresolved.length}. ${places}: ${unresolvedLocations.join(', ')}.`;
      if (unresolved.some((change) => !foreignChanges.includes(change))) {
        throw new Error(forLawyer(`Eksport czysty (.final.docx) jest zablokowany. ${unresolvedMessage}`));
      }
      if (foreignChanges.length > 0) {
        const uniqueAuthors = Array.from(new Set(foreignChanges.map((c) => c.author.trim() || 'autor nieznany'))).join(', ');
        const locations = [...new Set(foreignChanges.filter((change) => change.partName && change.partName !== 'word/document.xml').map((change) => change.locationLabel))].sort();
        const outsideBody = locations.length
          ? ` ${locations.length === 1 ? 'Miejsce' : 'Miejsca'} poza treścią główną: ${locations.join(', ')}.`
          : '';
        const instruction = unresolved.length
          ? unresolvedMessage
          : 'Przyjmij lub odrzuć każdą z tych zmian przed wygenerowaniem wersji czystej.';
        const blockingForeignAuthors = new Set(foreignChanges.map((c) => c.author));
        const blockingAliasWarnings = (snapshot.authorAliasWarnings ?? []).filter((w) =>
          blockingForeignAuthors.has(w.alias),
        );
        const aliasHint = buildCleanExportAliasHint(blockingAliasWarnings, this.defaultAuthor);
        throw new Error(forLawyer(
          `Eksport czysty (.final.docx) jest zablokowany: pozostały otwarte zmiany innych autorów (liczba zmian: ${foreignChanges.length}, autorzy: ${uniqueAuthors}).${outsideBody} ${instruction}${aliasHint}`
        ));
      }
      // DEC-04 / A10: the clean export accepts the changes of the assistant and of the lawyer; one that still carries a
      // verification flag is accepted only on the explicit confirmation that comes with the call.
      const flaggedIds = new Set(flaggedChangeIds(snapshot.trackedChanges, own));
      const flagged = [...new Map(snapshot.trackedChanges
        .filter((change) => flaggedIds.has(change.changeId))
        .map((change) => [change.changeId, change])).values()];
      if (flagged.length > 0 && !trial) this.assertFlagsConfirmed(session, flagged, flaggedIds, options, 'clean');
      flaggedChanges.push(...flagged.map((change) => ({ changeId: change.changeId, author: change.author })));
      // R4g D8: the other changes of the assistant and of the lawyer that the clean export accepts.
      ordinaryChanges.push(...[...new Map(snapshot.trackedChanges
        .filter((change) => own.has(change.author) && !flaggedIds.has(change.changeId))
        .map((change) => [change.changeId, change])).values()].map((change) => ({ changeId: change.changeId, author: change.author })));
      // R4h D8: tracked changes of formatting (w:rPrChange, w:pPrChange, ...) of the same authors are accepted by the same export.
      const listed = new Set(ordinaryChanges.map((change) => change.changeId));
      ordinaryChanges.push(...(await listFormattingRevisions(session.lastGoodBytes))
        .filter((revision) => own.has(revision.author) && !listed.has(revision.changeId))
        .map((revision) => ({ changeId: revision.changeId, author: revision.author })));
    }

    const forbiddenLeakTokens = [
      'Asystent',
      // The path is compared as a path (A5): the name of the case folder alone is an ordinary word ("Umowy", "Kowalski").
      this.realWorkspaceDir,
      model.docId,
      ...modelTokens,
    ];

    // The engine serialises the working copy; from here on the export layer works on bytes only.
    let serialized = precomputed?.serialized ?? await session.serialize();
    // R4g B4: hidden text travels to the other side unless the lawyer decides. A trial export (the lists of blockers) does not
    // apply the decision: the sentence is added to the lists by exportInfo, so the other blockers stay visible.
    let hiddenDecision: PreparedExport['hiddenText'];
    const hidden = precomputed?.hidden ?? await findHiddenText(serialized);
    if (hidden.length > 0 && !trial) {
      const decision = options.hiddenText;
      if (decision === undefined) throw new Error(hiddenTextMessage(hidden));
      if (decision.fingerprint !== hiddenTextFingerprint(hidden)) throw new Error(hiddenTextStaleMessage);
      if (decision.action === 'remove') serialized = (await removeHiddenText(serialized)).buffer;
      hiddenDecision = { action: decision.action, places: hiddenTextPlaces(hidden), remaining: hiddenTextPlaces(hidden) };
    }
    let assistantCommentsExcluded: number | undefined;
    let assistantCommentsIncluded: number | undefined;
    let otherCommentsExcluded: number | undefined;
    let guardBaseline: Uint8Array | undefined;
    let openFlagCount = 0;
    if (mode === 'redline') {
      // Break-it 1.1: the redline carries the unverified citations to the other side, so it asks for the same confirmation as the
      // clean export (the instruction: both buttons). A trial export (the lists of blockers) does not apply it.
      const snapshot = precomputed?.snapshot ?? await this.snapshotOf(session, 'none');
      const own = this.ownAuthors(docId);
      const flaggedIds = new Set(flaggedChangeIds(snapshot.trackedChanges, own));
      const flagged = [...new Map(snapshot.trackedChanges
        .filter((change) => flaggedIds.has(change.changeId))
        .map((change) => [change.changeId, change])).values()];
      openFlagCount = flagged.length;
      if (flagged.length > 0 && !trial) this.assertFlagsConfirmed(session, flagged, flaggedIds, options, 'redline');
      // KOM-05 / A24: the assistant's comments are internal unless the lawyer chose to send them (all, or chosen threads, R4g D6).
      // R4g B5: the comments of the lawyer marked internal never go.
      const { byWid, found } = await this.reconcileIdentities(docId, serialized);
      const marks = this.internalComments.get(docId) ?? [];
      const lost = marks.filter((mark) => !found.has(mark.commentId));
      // R4h A: a mark that cannot be found again fails closed: nothing leaves until the lawyer decides.
      if (lost.length > 0) {
        const known = this.identities.get(docId) ?? [];
        throw new Error(internalMarkLostMessage(lost.map((mark) => known.find((identity) => identity.id === mark.commentId)?.preview ?? '')));
      }
      const internal = new Set(marks.map((mark) => `c_${[...byWid.values()].find((identity) => identity.id === mark.commentId)!.wid}`));
      // R4j: a thread is picked by the identity of its comment, never by a package number.
      const asPackageId = (id: string): string => {
        const identity = [...byWid.values()].find((candidate) => candidate.id === id);
        return identity ? `c_${identity.wid}` : `nieznany:${id}`;
      };
      let wanted: string[] | undefined;
      if (options.includeAssistantCommentIds !== undefined) {
        const fingerprints = options.includeAssistantCommentFingerprints;
        if (fingerprints === undefined) throw new Error(threadFingerprintsMissingMessage);
        const threads = await listAssistantThreads(serialized);
        wanted = options.includeAssistantCommentIds.map((id) => {
          const thread = threads.find((candidate) => candidate.id === asPackageId(id));
          if (!thread) throw new Error(`Nie ma komentarza Asystenta o identyfikatorze ${id}. Odśwież okno eksportu.`);
          if (fingerprints[id] !== thread.fingerprint) throw new Error(threadChangedMessage(id));
          return thread.id;
        });
      }
      const total = precomputed?.assistantCommentCount ?? (await countAssistantComments(serialized)).total;
      const keepAll = options.assistantComments === 'include';
      if (keepAll && internal.size === 0) {
        assistantCommentsExcluded = 0;
        assistantCommentsIncluded = total;
        otherCommentsExcluded = 0;
      } else {
        const exclusion = { keepAll, keep: new Set(wanted ?? []), internal };
        const left = await excludeAssistantComments(serialized, 'Asystent', exclusion);
        // R4h D: replies of other people leave with their thread; the guard of the other authors' elements compares with the file
        // from which the same comments were taken out, so it still protects everything else.
        if (left.removed > left.removedAssistant) guardBaseline = (await excludeAssistantComments(session.lastGoodBytes, 'Asystent', exclusion)).buffer;
        serialized = left.buffer;
        assistantCommentsExcluded = left.removedAssistant;
        assistantCommentsIncluded = Math.max(0, total - left.removedAssistant);
        otherCommentsExcluded = left.removed - left.removedAssistant;
      }
    }
    const remapAliases = !this.authorConfigured && targetAuthor !== this.defaultAuthor
      ? [...new Set([...this.confirmedAliasesOf(docId), this.defaultAuthor])]
      : this.confirmedAliasesOf(docId);
    const exported = await exportBytesForClient(serialized, {
      mode,
      lawyerAuthor: targetAuthor,
      forbiddenLeakTokens,
      originalZipBytes: this.originalBytes.get(docId),
      cleanRevisionAuthors: this.ownAuthors(docId),
      remapAliases,
      assistantCommentsLeftOut: mode === 'redline' && options.assistantComments !== 'include' && (assistantCommentsIncluded ?? 0) === 0,
    });
    const { buffer, leakAudit } = exported;

    if (!leakAudit.passed) {
      const findings = leakAudit.leaks.map((leak) => describeLeak(leak, model.docId, modelTokens)).sort();
      throw new Error(`Anulowano eksport. ${findings.join(' ')}`);
    }
    await assertWellFormedDocxXml(buffer, this.originalBytes.get(docId));
    {
      const own = new Set(this.ownAuthors(docId));
      own.add(targetAuthor);
      const violation = await this.foreignViolation(guardBaseline ?? session.lastGoodBytes, buffer, [], mode === 'clean', false, own);
      if (violation) throw new ForeignInvariantError(violation);
    }
    // R4h B4: what the journal says about the hidden text is read from the file that goes out, not from the decision.
    if (hiddenDecision) hiddenDecision.remaining = hiddenTextPlaces(await findHiddenText(buffer));
    return { targetAuthor, ...exported, assistantCommentsExcluded, assistantCommentsIncluded, otherCommentsExcluded, hiddenText: hiddenDecision, flaggedChanges, ordinaryChanges, openFlagCount };
  }

  /**
   * DEC-04 / R4b / R4c: the export of a document with changes flagged "do sprawdzenia" needs the lawyer's confirmation for exactly those
   * changes, their content and the revision of the document they saw. The clean export accepts them; the redline hands them to the other side.
   */
  private assertFlagsConfirmed(
    session: EngineSession,
    flagged: ReadonlyArray<TrackedChangeSummary>,
    flaggedIds: ReadonlySet<string>,
    options: ExportOptions,
    mode: ExportMode,
  ): void {
    if (options.confirmFlaggedAcceptance !== true) throw new Error(flaggedAcceptanceMessage(flagged, mode));
    // R4b: the confirmation is for exactly the changes and the revision the lawyer saw, not for "any flags".
    const confirmedIds = options.confirmedChangeIds;
    const confirmedRevision = options.confirmedDocRevision;
    if (confirmedIds === undefined || confirmedRevision === undefined) throw new Error(confirmationWithoutIdsMessage);
    const confirmed = new Set(confirmedIds);
    const unconfirmed = [...flaggedIds].filter((id) => !confirmed.has(id)).length;
    const currentRevision = session.projection.docRevision;
    if (unconfirmed > 0 || confirmed.size !== flaggedIds.size || confirmedRevision !== currentRevision) {
      throw new Error(flaggedConfirmationStaleMessage(confirmed.size, flaggedIds.size, unconfirmed, confirmedRevision, currentRevision));
    }
    // R4c: the same ids in the same revision can still stand for another content (a file edited outside the editor).
    const confirmedFingerprints = options.confirmedFingerprints;
    if (confirmedFingerprints === undefined) throw new Error(confirmationWithoutFingerprintsMessage);
    const changedContent = flagged.filter((change) => confirmedFingerprints[change.changeId] !== changeFingerprint(change)).length;
    if (changedContent > 0) throw new Error(flaggedContentChangedMessage(changedContent));
  }

  /** R4h C: the story anchors of the last good bytes; a package that cannot be read has none (the export itself refuses it). */
  private async storyAnchorsOf(session: EngineSession): Promise<Awaited<ReturnType<typeof listStoryAnchors>>> {
    try {
      return await listStoryAnchors(session.lastGoodBytes);
    } catch {
      return [];
    }
  }

  /**
   * EKS-08: what stops each export, read from a trial export in memory (the same code as the real one) and kept for
   * the revision of the document. The older analysis of the package adds its sentences after the one the export
   * itself gave, so the lawyer reads every reason; an empty list always means that the export succeeds.
   */
  private async exportInfo(session: EngineSession, analysed: DocumentSnapshot): Promise<ExportInfo> {
    const revision = session.projection.docRevision;
    const cached = this.exportInfoCache.get(session);
    if (cached && cached.revision === revision) return cached.info;
    const docId = session.projection.docId;

    // Precompute shared per-revision artifacts once so trial('redline') and trial('clean') do not re-read/re-scan the ZIP.
    let canonicalNamespacesChecked = false;
    try {
      await assertCanonicalNamespaces(session.lastGoodBytes);
      canonicalNamespacesChecked = true;
    } catch {
      // let trial() surface the exact refusal message
    }
    let serialized: Uint8Array | undefined;
    try {
      serialized = await session.serialize();
    } catch {
      // let trial() surface the exact refusal message
    }
    let assistantComments = 0;
    try {
      assistantComments = (await countAssistantComments(serialized ?? session.lastGoodBytes)).total;
    } catch {
      assistantComments = 0;
    }
    let hidden: Awaited<ReturnType<typeof findHiddenText>> = [];
    let hiddenChecked = false;
    try {
      hidden = await findHiddenText(serialized ?? session.lastGoodBytes);
      hiddenChecked = true;
    } catch {
      // a package that cannot be read is refused by the export itself
    }

    const preparedCache: Partial<Record<ExportMode, {
      sourceBytes: Uint8Array;
      originalBytes: Buffer | undefined;
      targetAuthor: string;
      minute: string;
      ownKey: string;
      aliasesKey: string;
      internalKey: string;
      hasHiddenText: boolean;
      prepared: PreparedExport;
    }>> = {};
    const ownKey = [...this.ownAuthors(docId)].sort().join('\u0000');
    const aliasesKey = this.confirmedAliasesOf(docId).join('\u0000');
    const internalKey = (this.internalComments.get(docId) ?? []).map((mark) => mark.commentId).sort().join('\u0000');

    const trial = async (mode: ExportMode, options: ExportOptions, known: readonly string[] = [], cacheResult = false): Promise<string[]> => {
      try {
        const prepared = await this.prepareExport(session, mode, this.defaultAuthor, options, true, {
          snapshot: analysed,
          serialized,
          hidden: hiddenChecked ? hidden : undefined,
          assistantCommentCount: serialized ? assistantComments : undefined,
          canonicalNamespacesChecked,
        });
        if (cacheResult) {
          preparedCache[mode] = {
            sourceBytes: session.lastGoodBytes,
            originalBytes: this.originalBytes.get(docId),
            targetAuthor: prepared.targetAuthor,
            minute: prepared.exportDateMinute,
            ownKey,
            aliasesKey,
            internalKey,
            hasHiddenText: hidden.length > 0,
            prepared,
          };
        }
        return [];
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        return [...new Set([message, ...known])];
      }
    };

    const info: ExportInfo = {
      assistantComments,
      redline: await trial('redline', { assistantComments: 'exclude' }, analysed.clientExportBlockers ?? [], true),
      clean: await trial('clean', {}, analysed.cleanExportBlockers ?? analysed.clientExportBlockers ?? [], true),
    };
    if (assistantComments > 0) info.redlineWithComments = await trial('redline', { assistantComments: 'include' }, analysed.clientExportBlockers ?? []);
    // R4g B4: undecided hidden text blocks both exports until the lawyer decides on the export screen.
    if (hidden.length > 0) {
      const message = hiddenTextMessage(hidden);
      info.hiddenText = { places: hiddenTextPlaces(hidden), locations: hidden.map((finding) => `${finding.place}: ${finding.runs}`), message, fingerprint: hiddenTextFingerprint(hidden), previews: hiddenTextPreviews(hidden) };
      info.redline = [message, ...info.redline];
      info.clean = [message, ...info.clean];
      if (info.redlineWithComments) info.redlineWithComments = [message, ...info.redlineWithComments];
    }
    // R-PDF-F (additive): detect fonts outside the bundled @stll/folio-fonts families so both UI and MCP can warn before PDF export.
    try {
      const missingFonts = await detectMissingPdfFonts(session.lastGoodBytes);
      if (missingFonts.length > 0) {
        info.missingFonts = missingFonts;
      }
    } catch {
      // ignore unreadable package; PDF export itself handles verification
    }
    this.exportInfoCache.set(session, { revision, info, prepared: preparedCache });
    return info;
  }

  async exportForClient(
    docId: string,
    mode: unknown,
    lawyerAuthor?: string,
    rawOptions: ExportOptions = {},
  ): Promise<ExportResult> {
    if (mode !== 'clean' && mode !== 'redline') {
      throw new Error('Pole mode eksportu musi mieć wartość clean lub redline.');
    }
    const options = validateExportOptions(rawOptions);
    // Break-it 1.5: the windows of the document (not only the one that asked) save their typing before the export is made.
    return this.withWindowsFlushed(docId, () => this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
      const model = session.projection;

      // R-WC1 / G2: refuse exporting stale memory when X.docx or X.asystent.docx changed on disk.
      this.assertNoExternalChange(docId, model.originalPath, model.workingPath, 'export');

      const suffix = mode === 'redline' ? '.klient.docx' : '.final.docx';
      const outputPath = this.resolveDerivedOutputPath(model.originalPath, suffix);
      const preCheck = this.checkDerivedOutputTarget(outputPath);
      if (preCheck.refusal) throw new Error(preCheck.refusal);
      this.assertDerivedOutputOverwrite(outputPath, preCheck.exists, options.overwrite === true);

      const prepared = await this.prepareExport(session, mode, lawyerAuthor, options);
      const { targetAuthor, buffer, exportDateMinute, authorRemappedCount, revisionDateUpdatedCount, rsidStrippedCount, assistantLeakCount, leakAudit } = prepared;

      this.assertNoExternalChange(docId, model.originalPath, model.workingPath, 'export');
      const writeCheck = this.checkDerivedOutputTarget(outputPath);
      if (writeCheck.refusal) throw new Error(writeCheck.refusal);
      this.assertDerivedOutputOverwrite(outputPath, writeCheck.exists, options.overwrite === true);
      writeFileAtomicSync(outputPath, buffer);
      const exportStamp = stampFile(outputPath);
      if (exportStamp) this.exportStamps.set(outputPath, exportStamp);
      await this.rememberAuthorIfUnconfigured(targetAuthor, docId);

      const currentOriginalSha = this.sha256File(model.originalPath);
      const originalIntact = currentOriginalSha === model.originalSha256;
      const outputFileName = path.basename(outputPath);
      // R4k: the link names THIS export (the sha256 of the file just written); a newer export or a changed document retires it.
      // The id is the start of the file's sha256 plus a number that grows with every export, so two exports with the same bytes still have their own links.
      const fileSha = crypto.createHash('sha256').update(buffer).digest('hex');
      this.exportSequence += 1;
      const exportId = `${fileSha.slice(0, 24)}-${this.exportSequence}`;
      this.latestExports.set(`${docId}:${mode}`, { exportId, sha256: fileSha, docRevision: model.docRevision });

      this.appendLog(docId, {
        tool: 'export_for_client',
        status: 'applied',
        summary: `Wyeksportowano ${outputFileName} (${mode === 'redline' ? 'wersja z rejestracją zmian' : 'wersja czysta finalna'}, autor: ${targetAuthor}, skan pakietu: ${polishCount(leakAudit.scannedFiles, 'plik', 'pliki', 'plików')}, liczba wykrytych par plik–niedozwolony ciąg: ${leakAudit.leaks.length}).`,
      });
      if (prepared.hiddenText) {
        this.appendLog(docId, {
          tool: 'export_for_client',
          status: 'applied',
          summary: hiddenTextLogSentence(prepared.hiddenText, outputFileName),
        });
      }
      const cleanDecisionKey =
        mode === 'clean' && (prepared.flaggedChanges.length > 0 || prepared.ordinaryChanges.length > 0)
          ? `${model.docRevision}:${prepared.flaggedChanges.map((c) => c.changeId).sort().join(',')}:${prepared.ordinaryChanges.map((c) => c.changeId).sort().join(',')}`
          : null;
      if (prepared.flaggedChanges.length > 0) {
        // DEC-04: what the clean export accepted on the lawyer's confirmation is a decision, and the journal says so.
        const authors = [...new Set(prepared.flaggedChanges.map((change) => change.author))].join(', ');
        const decision = this.appendDecision(docId, {
          decidedBy: this.defaultAuthor,
          action: 'accept', // Trop contract: only the existing action values; "at export" is in the session log entry below.
          targetAuthor: authors,
          count: prepared.flaggedChanges.length,
          changeIds: prepared.flaggedChanges.map((change) => change.changeId),
          context: 'clean_export',
        });
        this.appendLog(docId, {
          tool: 'export_for_client',
          status: 'applied',
          summary: `Przyjęto przy eksporcie: ${prepared.flaggedChanges.length} (zmiany oznaczone jako „do sprawdzenia”, autor: ${authors}; plik ${outputFileName}, na potwierdzenie prawnika).`,
          decision,
        });
      }
      // R4g D8: one summary entry per author for the ordinary changes the clean export accepted.
      for (const author of [...new Set(prepared.ordinaryChanges.map((change) => change.author))]) {
        const changeIds = prepared.ordinaryChanges.filter((change) => change.author === author).map((change) => change.changeId);
        const decision = this.appendDecision(docId, {
          decidedBy: this.defaultAuthor,
          action: 'accept_all_by_author',
          targetAuthor: author,
          count: changeIds.length,
          changeIds,
          context: 'clean_export',
        });
        this.appendLog(docId, {
          tool: 'export_for_client',
          status: 'applied',
          summary: `Przyjęto przy eksporcie czystym: ${changeIds.length} (zmiany bez oznaczenia „do sprawdzenia”, autor: ${author}; plik ${outputFileName}).`,
          decision,
        });
      }
      if (cleanDecisionKey) {
        this.loggedCleanDecisionKey.set(docId, cleanDecisionKey);
      }
      this.persistSession(session);

      return {
        mode,
        outputFileName,
        outputPath,
        authorMappedFrom: 'Asystent',
        authorMappedTo: targetAuthor,
        exportDateMinute,
        authorRemappedCount,
        revisionDateUpdatedCount,
        rsidStrippedCount,
        originalSha256: currentOriginalSha,
        originalIntact,
        assistantLeakCount,
        leakAudit,
        sizeBytes: buffer.byteLength,
        downloadUrl: `/api/documents/${encodeURIComponent(docId)}/export/${mode}/download?export=${exportId}`,
        exportId,
        folioMarkupRemovedCount: prepared.folioMarkupRemovedCount,
        ...(mode === 'redline'
          ? { assistantCommentsExcluded: prepared.assistantCommentsExcluded, assistantCommentsIncluded: prepared.assistantCommentsIncluded, otherCommentsExcluded: prepared.otherCommentsExcluded }
          : { flaggedChangesAccepted: prepared.flaggedChanges.length }),
        ...(prepared.hiddenText ? { hiddenText: prepared.hiddenText } : {}),
      };
    }));
  }

  /**
   * R6c: exports a PDF of the clean final document (`X.final.pdf` next to `X.final.docx`)
   * from the exact same clean bytes produced by `prepareExport(..., 'clean', ...)`, running
   * `@stll/folio-core` `exportDocxToPdf` and the three R6c verification guards in a lazy worker thread.
   */
  async exportPdf(
    docId: string,
    lawyerAuthor?: string,
    rawOptions: ExportPdfOptions = {},
  ): Promise<ExportPdfResult> {
    // Break-it 1.5: the windows of the document save their typing first, as for the other exports.
    return this.withWindowsFlushed(typeof docId === 'string' ? docId.trim() : '', () => this.exportPdfNow(docId, lawyerAuthor, rawOptions));
  }

  private async exportPdfNow(
    docId: string,
    lawyerAuthor?: string,
    rawOptions: ExportPdfOptions = {},
  ): Promise<ExportPdfResult> {
    if (this.closed) {
      return {
        ok: false,
        code: 'pdf_engine_failed',
        reason: PDF_WORKER_SHUTDOWN_MESSAGE,
      };
    }

    const trimmedDocId = typeof docId === 'string' ? docId.trim() : '';
    if (!trimmedDocId) {
      return {
        ok: false,
        code: 'invalid_request',
        reason: PDF_HUB_SENTENCES.missingDocId,
      };
    }

    let cleanOptions: ExportOptions;
    try {
      cleanOptions = validateExportOptions(rawOptions);
    } catch (err) {
      return {
        ok: false,
        code: 'invalid_request',
        reason: err instanceof Error ? err.message : 'Nieprawidłowe opcje eksportu PDF.',
      };
    }

    const overwrite = rawOptions?.overwrite === true;
    let warningConfirmation: { fingerprint: string; docRevision: number; docId: string; cleanContentSha256: string } | undefined;
    if (rawOptions?.warningConfirmation !== undefined) {
      const wc = rawOptions.warningConfirmation as unknown;
      const obj = wc !== null && typeof wc === 'object' && !Array.isArray(wc) ? (wc as Record<string, unknown>) : null;
      if (
        !obj ||
        typeof obj.fingerprint !== 'string' ||
        obj.fingerprint === '' ||
        typeof obj.docId !== 'string' ||
        obj.docId === '' ||
        typeof obj.cleanContentSha256 !== 'string' ||
        obj.cleanContentSha256 === '' ||
        !Number.isInteger(obj.docRevision)
      ) {
        return {
          ok: false,
          code: 'invalid_request',
          reason: PDF_HUB_SENTENCES.invalidWarningConfirmation,
        };
      }
      warningConfirmation = {
        fingerprint: obj.fingerprint,
        docRevision: obj.docRevision as number,
        docId: obj.docId,
        cleanContentSha256: obj.cleanContentSha256,
      };
    }

    return this.enqueueForDoc(trimmedDocId, async (): Promise<ExportPdfResult> => {
      if (this.closed) {
        return {
          ok: false,
          code: 'pdf_engine_failed',
          reason: PDF_WORKER_SHUTDOWN_MESSAGE,
        };
      }

      const session = this.sessions.get(trimmedDocId);
      if (!session) {
        return {
          ok: false,
          code: 'document_not_found',
          reason: `Nie znaleziono dokumentu ${trimmedDocId}`,
        };
      }
      const model = session.projection;

      if (warningConfirmation && warningConfirmation.docId !== trimmedDocId) {
        return {
          ok: false,
          code: 'stale_warning_confirmation',
          reason: PDF_HUB_SENTENCES.staleDocId,
        };
      }

      if (warningConfirmation && warningConfirmation.docRevision !== model.docRevision) {
        return {
          ok: false,
          code: 'stale_warning_confirmation',
          reason: PDF_HUB_SENTENCES.staleRevision(warningConfirmation.docRevision, model.docRevision),
        };
      }

      let outputPath: string;
      try {
        outputPath = this.resolveDerivedOutputPath(model.originalPath, '.final.pdf');
      } catch (err) {
        return {
          ok: false,
          code: 'unsafe_output_path',
          reason: err instanceof Error ? err.message : 'Odmowa dostępu: katalog docelowy wykracza poza sandbox.',
        };
      }
      const outputFileName = path.basename(outputPath);

      // R-WC1 / G2: refuse exporting PDF from stale memory when X.docx or X.asystent.docx changed on disk.
      const preExternal = this.detectExternalChange(trimmedDocId, model.originalPath, model.workingPath, 'export');
      if (preExternal) {
        this.emit({ type: 'doc:external_change', docId: trimmedDocId, payload: preExternal });
        return {
          ok: false,
          code: 'external_change',
          outputFileName,
          reason: preExternal.message,
        };
      }

      const preTarget = this.checkDerivedOutputTarget(outputPath);
      if (preTarget.refusal) {
        return {
          ok: false,
          code: 'unsafe_output_path',
          outputFileName,
          reason: preTarget.refusal,
        };
      }
      if (!overwrite && preTarget.exists) {
        return {
          ok: false,
          code: 'output_exists',
          outputFileName,
          reason: `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowy plik PDF.`,
        };
      }

      // Produce the exact clean bytes (.final.docx) through every existing clean-export blocker.
      let prepared: PreparedExport;
      try {
        prepared = await this.prepareExport(session, 'clean', lawyerAuthor, cleanOptions);
      } catch (err) {
        return {
          ok: false,
          code: 'clean_export_blocked',
          outputFileName,
          reason: err instanceof Error ? err.message : 'Eksport czysty jest zablokowany.',
        };
      }

      const cleanContentSha256 = await hashCleanDocxPackage(prepared.buffer);
      if (warningConfirmation && warningConfirmation.cleanContentSha256 !== cleanContentSha256) {
        return {
          ok: false,
          code: 'stale_warning_confirmation',
          outputFileName,
          reason: PDF_HUB_SENTENCES.staleCleanContent,
        };
      }

      // Run folio-core exportDocxToPdf + the three R6c-B/C guards in the lazy worker thread.
      const pdfTimestamp = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(prepared.exportDateMinute)
        ? `${prepared.exportDateMinute}:00Z`
        : new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');

      const coreResult = await runPdfExportInWorker(prepared.buffer, {
        timestamp: pdfTimestamp,
        ...(warningConfirmation ? { confirmWarningsFingerprint: warningConfirmation.fingerprint } : {}),
      });

      if (this.closed) {
        return {
          ok: false,
          code: 'pdf_engine_failed',
          outputFileName,
          reason: PDF_WORKER_SHUTDOWN_MESSAGE,
        };
      }

      if (!coreResult.ok) {
        const { warningFingerprint, ...restCore } = coreResult;
        return {
          ...restCore,
          outputFileName,
          ...(warningFingerprint
            ? {
                warningConfirmation: {
                  fingerprint: warningFingerprint,
                  docRevision: model.docRevision,
                  docId: trimmedDocId,
                  cleanContentSha256,
                },
              }
            : {}),
        };
      }

      // Re-check external change, lstat (symlink / non-regular) and collision synchronously right before atomic write.
      const writeExternal = this.detectExternalChange(trimmedDocId, model.originalPath, model.workingPath, 'export');
      if (writeExternal) {
        this.emit({ type: 'doc:external_change', docId: trimmedDocId, payload: writeExternal });
        return {
          ok: false,
          code: 'external_change',
          outputFileName,
          reason: writeExternal.message,
        };
      }
      const writeTarget = this.checkDerivedOutputTarget(outputPath);
      if (writeTarget.refusal) {
        return {
          ok: false,
          code: 'unsafe_output_path',
          outputFileName,
          reason: writeTarget.refusal,
        };
      }
      if (!overwrite && writeTarget.exists) {
        return {
          ok: false,
          code: 'output_exists',
          outputFileName,
          reason: `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowy plik PDF.`,
        };
      }

      writeFileAtomicSync(outputPath, coreResult.bytes);
      await this.rememberAuthorIfUnconfigured(prepared.targetAuthor, trimmedDocId);

      const currentOriginalSha = this.sha256File(model.originalPath);
      const originalIntact = currentOriginalSha === model.originalSha256;
      const fileSha = crypto.createHash('sha256').update(coreResult.bytes).digest('hex');
      this.exportSequence += 1;
      const exportId = `${fileSha.slice(0, 24)}-${this.exportSequence}`;
      this.latestExports.set(`${trimmedDocId}:pdf`, { exportId, sha256: fileSha, docRevision: model.docRevision });

      const warningsNote = coreResult.warnings.length > 0
        ? ` (zapisano z potwierdzonymi ostrzeżeniami: ${coreResult.warnings.length})`
        : '';
      this.appendLog(trimmedDocId, {
        tool: 'export_pdf',
        status: 'applied',
        summary: `Wyeksportowano ${outputFileName} (PDF wersji czystej, liczba stron: ${coreResult.pageCount}, autor: ${prepared.targetAuthor})${warningsNote}.`,
      });
      if (prepared.hiddenText) {
        this.appendLog(trimmedDocId, {
          tool: 'export_pdf',
          status: 'applied',
          summary: hiddenTextLogSentence(prepared.hiddenText, outputFileName),
        });
      }
      // R6c-B: do not log a duplicate set of accept decisions if the exact same clean state was already logged by .final.docx (or an earlier PDF export at this revision).
      const cleanDecisionKey =
        prepared.flaggedChanges.length > 0 || prepared.ordinaryChanges.length > 0
          ? `${model.docRevision}:${prepared.flaggedChanges.map((c) => c.changeId).sort().join(',')}:${prepared.ordinaryChanges.map((c) => c.changeId).sort().join(',')}`
          : null;
      const alreadyLogged = cleanDecisionKey !== null && this.loggedCleanDecisionKey.get(trimmedDocId) === cleanDecisionKey;
      if (!alreadyLogged) {
        if (prepared.flaggedChanges.length > 0) {
          const authors = [...new Set(prepared.flaggedChanges.map((change) => change.author))].join(', ');
          const decision = this.appendDecision(trimmedDocId, {
            decidedBy: this.defaultAuthor,
            action: 'accept',
            targetAuthor: authors,
            count: prepared.flaggedChanges.length,
            changeIds: prepared.flaggedChanges.map((change) => change.changeId),
            context: 'clean_export',
          });
          this.appendLog(trimmedDocId, {
            tool: 'export_pdf',
            status: 'applied',
            summary: `Przyjęto przy eksporcie PDF: ${prepared.flaggedChanges.length} (zmiany oznaczone jako „do sprawdzenia”, autor: ${authors}; plik ${outputFileName}, na potwierdzenie prawnika).`,
            decision,
          });
        }
        for (const author of [...new Set(prepared.ordinaryChanges.map((change) => change.author))]) {
          const changeIds = prepared.ordinaryChanges.filter((change) => change.author === author).map((change) => change.changeId);
          const decision = this.appendDecision(trimmedDocId, {
            decidedBy: this.defaultAuthor,
            action: 'accept_all_by_author',
            targetAuthor: author,
            count: changeIds.length,
            changeIds,
            context: 'clean_export',
          });
          this.appendLog(trimmedDocId, {
            tool: 'export_pdf',
            status: 'applied',
            summary: `Przyjęto przy eksporcie PDF: ${changeIds.length} (zmiany bez oznaczenia „do sprawdzenia”, autor: ${author}; plik ${outputFileName}).`,
            decision,
          });
        }
        if (cleanDecisionKey) {
          this.loggedCleanDecisionKey.set(trimmedDocId, cleanDecisionKey);
        }
      }
      this.persistSession(session);

      return {
        ok: true,
        outputFileName,
        outputPath,
        sizeBytes: coreResult.bytes.byteLength,
        pageCount: coreResult.pageCount,
        downloadUrl: `/api/documents/${encodeURIComponent(trimmedDocId)}/export/pdf/download?export=${exportId}`,
        exportId,
        originalSha256: currentOriginalSha,
        originalIntact,
        warnings: coreResult.warnings,
        unencodable: coreResult.unencodable,
        unsupported: coreResult.unsupported,
        overlapPages: coreResult.overlapPages,
        missingFonts: coreResult.missingFonts,
      };
    });
  }

  /**
   * EKS-10 / A3 / R6c: the file of an export of THIS document in this mode, found by document and mode (never by a bare file
   * name, which two cases in different folders may share). Throws a sentence when there is no such file yet.
   */
  exportFileFor(docId: string, mode: unknown, exportId?: string): { outputPath: string; fileName: string } {
    if (mode !== 'clean' && mode !== 'redline' && mode !== 'pdf') {
      throw new Error(PDF_HUB_SENTENCES.invalidExportMode);
    }
    const session = this.sessions.get(docId);
    if (!session) throw new Error(`Nie znaleziono dokumentu ${docId}`);
    const suffix = mode === 'redline' ? '.klient.docx' : mode === 'pdf' ? '.final.pdf' : '.final.docx';
    const wanted = this.resolveDerivedOutputPath(session.projection.originalPath, suffix);
    const fileName = path.basename(wanted);
    const targetCheck = this.checkDerivedOutputTarget(wanted);
    if (targetCheck.refusal) throw new Error(targetCheck.refusal);
    if (!targetCheck.exists) {
      throw new Error(`Dla dokumentu „${session.projection.fileName}” nie ma jeszcze pliku ${fileName}. Wygeneruj go w oknie eksportu.`);
    }
    const outputPath = this.resolveSandboxPath(wanted, false);
    if (exportId !== undefined) {
      // R4k: the link serves only the export it names, and only while that export is the newest one of this mode for this revision.
      const latest = this.latestExports.get(`${docId}:${mode}`);
      const gone = 'Ten plik eksportu został zastąpiony nowszym albo dokument zmienił się po jego wygenerowaniu; sprawdzono numer eksportu i wersję dokumentu. Wygeneruj plik ponownie w oknie eksportu.';
      if (!latest || latest.exportId !== exportId || latest.docRevision !== session.projection.docRevision) throw new ExportLinkGoneError(gone);
      if (this.sha256File(outputPath) !== latest.sha256) throw new ExportLinkGoneError(gone);
    }
    return { outputPath, fileName };
  }

  /**
   * R6b: compares two original `.docx` files in the workspace via `src/core/compare-versions.ts`
   * (run inside a lazy worker thread so Docxodus loads on the first compare only and never blocks
   * the hub's event loop) and saves `<stem of right>.redline.docx` next to the originals.
   */
  async compareWorkspaceDocuments(input: CompareWorkspaceOptions): Promise<CompareWorkspaceResult> {
    return this.compare.compareWorkspaceDocuments(input);
  }

  /**
   * R6b: resolves a generated `.redline.docx` download by compareId.
   * Throws ExportLinkGoneError (410) when replaced by a newer compare, or Error (404) when missing.
   */
  compareFileFor(compareId: string): { outputPath: string; fileName: string } {
    return this.compare.compareFileFor(compareId);
  }

  /** R-WC3 (G2): parses and validates optional openChanges policy (shared by compare-disk). */
  private parseOpenChangesOption(
    raw: unknown,
  ): { ok: true; value: OpenChangesPolicy | OpenChangesPerSide | undefined } | { ok: false; reason: string } {
    if (raw === undefined) return { ok: true, value: undefined };
    const validPolicies = new Set<OpenChangesPolicy>(['refuse', 'accept', 'reject', 'preserve']);
    if (typeof raw === 'string') {
      if (!validPolicies.has(raw as OpenChangesPolicy)) {
        return { ok: false, reason: 'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.' };
      }
      return { ok: true, value: raw as OpenChangesPolicy };
    }
    if (typeof raw === 'object' && raw !== null && !Array.isArray(raw)) {
      const obj = raw as { left?: unknown; right?: unknown };
      if (
        (obj.left !== undefined && (typeof obj.left !== 'string' || !validPolicies.has(obj.left as OpenChangesPolicy))) ||
        (obj.right !== undefined && (typeof obj.right !== 'string' || !validPolicies.has(obj.right as OpenChangesPolicy)))
      ) {
        return { ok: false, reason: 'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.' };
      }
      return {
        ok: true,
        value: {
          ...(obj.left ? { left: obj.left as OpenChangesPolicy } : {}),
          ...(obj.right ? { right: obj.right as OpenChangesPolicy } : {}),
        },
      };
    }
    return { ok: false, reason: 'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.' };
  }

  /**
   * R-WC3 (G2): compares the live in-memory LexDocx session (left) against the current file on disk (right:
   * `X.docx` or `X.asystent.docx`) using the same comparison worker, open-changes guards and `.redline.docx` output
   * as `compareWorkspaceDocuments`. Never modifies `X.docx` or `X.asystent.docx`.
   */
  async compareSessionWithDisk(
    docId: string,
    options: {
      target?: 'oryginał' | 'kopia robocza';
      openChanges?: OpenChangesPolicy | OpenChangesPerSide;
      overwrite?: boolean;
      /** R-WC3 review #1: optional live .docx bytes captured from the editing window (includes unsaved typing). */
      windowBytes?: Uint8Array;
    } = {},
  ): Promise<CompareWorkspaceResult> {
    if (this.closed) {
      return { ok: false, code: 'compare_engine_failed', reason: COMPARE_WORKER_SHUTDOWN_MESSAGE };
    }
    if (!this.authorConfigured) {
      return {
        ok: false,
        code: 'invalid_author',
        reason: 'Brak skonfigurowanego nazwiska prawnika w Hubie. Uruchom Hub z nazwiskiem prawnika (--author).',
      };
    }
    const trimmedDocId = typeof docId === 'string' ? docId.trim() : '';
    if (!trimmedDocId) {
      return { ok: false, code: 'invalid_selection', reason: 'Wskaż otwarty dokument (docId) do porównania z dyskiem.' };
    }
    if (options.target !== undefined && options.target !== 'oryginał' && options.target !== 'kopia robocza') {
      return {
        ok: false,
        code: 'invalid_selection',
        reason: 'Nieprawidłowy cel porównania z dyskiem. Dozwolone wartości: „oryginał” albo „kopia robocza”.',
      };
    }
    const parsedOpen = this.parseOpenChangesOption(options.openChanges);
    if (!parsedOpen.ok) {
      return { ok: false, code: 'invalid_selection', reason: parsedOpen.reason };
    }

    const captured = await this.enqueueForDoc(trimmedDocId, async () => {
      const session = this.sessions.get(trimmedDocId);
      if (!session) return null;
      const model = session.projection;
      const detected = this.detectExternalChange(trimmedDocId, model.originalPath, model.workingPath, 'open');
      const role: 'oryginał' | 'kopia robocza' = options.target ?? detected?.role ?? 'oryginał';
      const diskPath = role === 'kopia robocza' ? model.workingPath : model.originalPath;
      let leftBytes: Uint8Array;
      let usedWindowBytes = false;
      if (options.windowBytes && options.windowBytes.byteLength > 0) {
        try {
          await assertWellFormedDocxXml(Buffer.from(options.windowBytes), session.lastGoodBytes);
        } catch (err) {
          return {
            invalidWindowBytes:
              err instanceof Error
                ? `Przekazane bajty okna nie są poprawnym plikiem .docx: ${err.message}`
                : 'Przekazane bajty okna nie są poprawnym plikiem .docx.',
          } as const;
        }
        leftBytes = new Uint8Array(options.windowBytes.byteLength);
        leftBytes.set(options.windowBytes);
        usedWindowBytes = true;
      } else {
        leftBytes = new Uint8Array(session.lastGoodBytes.byteLength);
        leftBytes.set(session.lastGoodBytes);
      }
      return {
        leftBytes,
        usedWindowBytes,
        originalPath: model.originalPath,
        originalFileName: model.fileName,
        diskPath,
        diskFileName: path.basename(diskPath),
        role,
      };
    });

    if (!captured) {
      return { ok: false, code: 'file_not_found', reason: `Nie znaleziono otwartego dokumentu ${trimmedDocId}.` };
    }
    if ('invalidWindowBytes' in captured && typeof captured.invalidWindowBytes === 'string') {
      return { ok: false, code: 'invalid_input', reason: captured.invalidWindowBytes };
    }

    let diskStat: fs.Stats;
    try {
      diskStat = fs.lstatSync(captured.diskPath);
    } catch {
      return {
        ok: false,
        code: 'file_not_found',
        reason: `Plik „${captured.diskFileName}” (${captured.role}) nie istnieje już na dysku; nie można go porównać z otwartą sesją.`,
      };
    }
    if (diskStat.isSymbolicLink() || !diskStat.isFile()) {
      return {
        ok: false,
        code: 'unsafe_output_path',
        reason: `Plik „${captured.diskFileName}” na dysku nie jest zwykłym plikiem (np. jest dowiązaniem symbolicznym); przerwano porównanie.`,
      };
    }
    let safeDiskPath: string;
    try {
      safeDiskPath = this.resolveSandboxPath(captured.diskPath, false);
    } catch (err) {
      return {
        ok: false,
        code: 'unsafe_output_path',
        reason: err instanceof Error ? err.message : 'Odmowa dostępu: plik na dysku wykracza poza sandbox.',
      };
    }

    const overwrite = options.overwrite === true;
    let outputPath: string;
    try {
      outputPath = this.resolveDerivedOutputPath(captured.originalPath, '.redline.docx');
    } catch (err) {
      return {
        ok: false,
        code: 'unsafe_output_path',
        reason: err instanceof Error ? err.message : 'Odmowa dostępu: katalog docelowy wykracza poza sandbox.',
      };
    }
    const outputFileName = path.basename(outputPath);
    const preTarget = this.checkDerivedOutputTarget(outputPath);
    if (preTarget.refusal) {
      return { ok: false, code: 'unsafe_output_path', outputFileName, reason: preTarget.refusal };
    }
    if (!overwrite && preTarget.exists) {
      return {
        ok: false,
        code: 'output_exists',
        outputFileName,
        reason: `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.`,
      };
    }

    let rightBytes: Uint8Array;
    try {
      rightBytes = new Uint8Array(fs.readFileSync(safeDiskPath));
    } catch {
      return {
        ok: false,
        code: 'invalid_input',
        reason: `Nie udało się odczytać pliku „${captured.diskFileName}” z dysku.`,
      };
    }

    const coreResult = await runCompareInWorker(captured.leftBytes, rightBytes, {
      author: this.defaultAuthor,
      openChanges: parsedOpen.value,
    });

    if (this.closed) {
      return { ok: false, code: 'compare_engine_failed', reason: COMPARE_WORKER_SHUTDOWN_MESSAGE };
    }
    if (!coreResult.ok) {
      return coreResult;
    }

    const writeTarget = this.checkDerivedOutputTarget(outputPath);
    if (writeTarget.refusal) {
      return { ok: false, code: 'unsafe_output_path', outputFileName, reason: writeTarget.refusal };
    }
    if (!overwrite && writeTarget.exists) {
      return {
        ok: false,
        code: 'output_exists',
        outputFileName,
        reason: `Plik „${outputFileName}” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.`,
      };
    }

    writeFileAtomicSync(outputPath, coreResult.bytes);

    const compareId = this.compare.registerRedline(outputPath, outputFileName, coreResult.bytes);

    this.appendLog(trimmedDocId, {
      tool: 'compare_disk',
      status: 'applied',
      summary: `Porównano otwartą sesję z wersją na dysku („${captured.diskFileName}”, ${captured.role}) → zapisano ${outputFileName}.`,
    });

    return {
      ok: true,
      leftFileName: `${captured.originalFileName} (sesja w TropWord)`,
      rightFileName: `${captured.diskFileName} (wersja na dysku)`,
      outputFileName,
      outputPath,
      sizeBytes: coreResult.bytes.byteLength,
      downloadUrl: `/api/compare/${encodeURIComponent(compareId)}/download`,
      compareId,
      report: coreResult.report,
    };
  }

  /**
   * R-WC3 (G1 / G2): saves the live session (or live window bytes when provided) as a new standalone `.docx` copy
   * (`<stem>.kopia-YYYYMMDD-HHMMSS.docx`, local wall-clock time) using exclusive atomic creation (`linkSync` with
   * `COPYFILE_EXCL` fallback on filesystems without hard links). Never touches `X.docx`, `X.asystent.docx`, or any existing file.
   */
  async saveSessionAsCopy(docId: string, options: { windowBytes?: Uint8Array } = {}): Promise<SaveCopyResult> {
    if (this.closed) {
      throw new Error('Hub został zamknięty; nie zapisano kopii sesji.');
    }
    const trimmedDocId = typeof docId === 'string' ? docId.trim() : '';
    if (!trimmedDocId) throw new DocumentNotFoundError(trimmedDocId);
    return this.enqueueForDoc(trimmedDocId, async () => {
      if (this.closed) {
        throw new Error('Hub został zamknięty; nie zapisano kopii sesji.');
      }
      const session = this.sessions.get(trimmedDocId);
      if (!session) throw new DocumentNotFoundError(trimmedDocId);
      const model = session.projection;
      const realDir = fs.realpathSync(path.dirname(model.originalPath));
      if (realDir !== this.realWorkspaceDir && !realDir.startsWith(this.realWorkspaceDir + path.sep)) {
        throw new Error('Odmowa dostępu: katalog docelowy wykracza poza sandbox.');
      }

      let bytes: Uint8Array = session.lastGoodBytes;
      if (options.windowBytes && options.windowBytes.byteLength > 0) {
        try {
          await assertWellFormedDocxXml(Buffer.from(options.windowBytes), session.lastGoodBytes);
        } catch (err) {
          throw new Error(
            `Przekazane bajty okna nie są poprawnym plikiem .docx: ${err instanceof Error ? err.message : String(err)}`,
          );
        }
        bytes = options.windowBytes;
      }

      const ext = path.extname(model.originalPath);
      const stem = path.basename(model.originalPath, ext);
      const now = new Date();
      const pad2 = (n: number) => String(n).padStart(2, '0');
      const stamp = `${now.getFullYear()}${pad2(now.getMonth() + 1)}${pad2(now.getDate())}-${pad2(now.getHours())}${pad2(now.getMinutes())}${pad2(now.getSeconds())}`;
      const tmpPath = path.join(realDir, `.${stem}.kopia.tmp.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 8)}`);

      let fd: number;
      try {
        fd = fs.openSync(tmpPath, 'wx', 0o600);
      } catch (err) {
        throw lawyerWriteError(path.join(realDir, `${stem}.kopia.docx`), err);
      }
      try {
        fs.writeSync(fd, bytes, 0, bytes.byteLength, 0);
        fs.fsyncSync(fd);
      } finally {
        fs.closeSync(fd);
      }

      let targetPath = '';
      try {
        for (let attempt = 1; attempt <= 100; attempt += 1) {
          const suffix = attempt === 1 ? '' : `-${attempt}`;
          const candidate = path.join(realDir, `${stem}.kopia-${stamp}${suffix}.docx`);
          try {
            fs.linkSync(tmpPath, candidate);
            targetPath = candidate;
            break;
          } catch (err) {
            const code = (err as NodeJS.ErrnoException)?.code;
            if (code === 'EEXIST') continue;
            if (code === 'EPERM' || code === 'ENOTSUP' || code === 'EXDEV' || code === 'ENOSYS') {
              try {
                fs.copyFileSync(tmpPath, candidate, fs.constants.COPYFILE_EXCL);
                targetPath = candidate;
                break;
              } catch (copyErr) {
                if ((copyErr as NodeJS.ErrnoException)?.code === 'EEXIST') continue;
                try {
                  fs.unlinkSync(candidate);
                } catch {
                  // ignore cleanup failure on partial copy
                }
                throw copyErr;
              }
            }
            throw err;
          }
        }
      } finally {
        try {
          fs.unlinkSync(tmpPath);
        } catch {
          // ignore cleanup failure
        }
      }

      if (!targetPath) {
        throw new Error('Nie udało się wyznaczyć wolnej nazwy pliku kopii w katalogu roboczym.');
      }

      const fileName = path.basename(targetPath);
      const relativePath = path.relative(this.realWorkspaceDir, targetPath).split(path.sep).join('/');
      const sha256 = crypto.createHash('sha256').update(bytes).digest('hex');

      this.appendLog(trimmedDocId, {
        tool: 'save_as_copy',
        status: 'applied',
        summary: `Zapisano kopię sesji jako „${fileName}” bez nadpisywania pliku na dysku.`,
      });

      return {
        ok: true,
        fileName,
        relativePath,
        outputPath: targetPath,
        sizeBytes: bytes.byteLength,
        sha256,
      };
    });
  }

  /**
   * Executes any of the 9 MCP tools (8 PRD §4.2 tools + additive D18 propose_batch) through the serialized FIFO queue.
   */
  async executeMcpTool(toolName: string, args: Record<string, unknown>): Promise<unknown> {
    if (
      ['propose_edit', 'propose_insert_paragraph', 'propose_comment', 'propose_batch'].includes(toolName) &&
      Object.prototype.hasOwnProperty.call(args, 'author')
    ) {
      return { status: 'rejected', reason: 'nie zastosowano: narzędzie MCP otrzymało pole author.' };
    }
    // Break-it 1.4: the file written by save_working_copy holds what the windows of the document hold, so they save first.
    if (toolName === 'save_working_copy') {
      return this.withWindowsFlushed(String(args.docId || this.activeDocId || ''), () => this.executeTool(toolName, args, 'Asystent'));
    }
    // R3n D3a: a window holds the lawyer's typing from the flush until the operation is loaded; editor:release (after
    // the operation's doc:revision, or with none when it was refused) tells it the operation ended.
    const releaseDocId = agentTargetAnchors(toolName, args) ? String(args.docId || this.activeDocId || '') : '';
    // R3o S1: the release names the flush of this operation, so it ends only this operation's hold in the window.
    const flush: EditorFlushGuard = {};
    try {
      const editing = await this.flushEditorBeforeAgent(toolName, args, flush);
      if (editing) return editing;
      // R3p B3a: the caret and unsaved-paragraph check runs inside the document queue, against the current bytes.
      const result = await this.executeTool(toolName, args, 'Asystent', flush);
      if (result && typeof result === 'object' && 'verifications' in result && Array.isArray(result.verifications)) {
        return { ...result, verificationDisplay: result.verifications.map(formatVerificationDisplay) };
      }
      if (
        result &&
        typeof result === 'object' &&
        'steps' in result &&
        Array.isArray((result as { steps?: unknown }).steps)
      ) {
        const steps = (result as { steps: Array<Record<string, unknown>> }).steps.map((step) =>
          Array.isArray(step.verifications)
            ? { ...step, verificationDisplay: (step.verifications as CitationVerification[]).map(formatVerificationDisplay) }
            : step,
        );
        return { ...result, steps };
      }
      return result;
    } finally {
      if (releaseDocId) this.emit({ type: 'editor:release', docId: releaseDocId, payload: flush.flushId ? { flushId: flush.flushId } : {} });
    }
  }

  async applyLawyerProposal(
    toolName: 'propose_insert_paragraph' | 'propose_comment',
    args: Record<string, unknown>
  ): Promise<unknown> {
    const result = await this.executeTool(toolName, args, this.defaultAuthor);
    const session = this.sessions.get(String(args.docId || ''));
    if (
      session &&
      result &&
      typeof result === 'object' &&
      'reason' in result &&
      typeof (result as { reason?: unknown }).reason === 'string'
    ) {
      const reason = humanizeLawyerMessage(
        (result as { reason: string }).reason,
        anchorIdsInSnapshotOrder(session.projection.blocks),
      );
      return { ...result, reason };
    }
    return result;
  }

  private async executeTool(toolName: string, args: Record<string, unknown>, author: string, guard: EditorFlushGuard = {}): Promise<unknown> {
    if (toolName === 'open_document') {
      const filePath = String(args.filePath || '');
      // A20 / PROP-11: the agent never chooses `draft`. The document opens in review, or in the mode the lawyer
      // chose earlier (kept in the case file or in memory).
      const opened = await this.openDocument(filePath, 'review');
      // QA R4 round 3: the windows learn that the agent opened a document (every window, not only the one on it), so the
      // window shows it as the tool promises (instrukcja §5); the window switches the way the document list does.
      this.emit({ type: 'doc:opened', payload: { docId: opened.docId, fileName: opened.fileName, relativePath: path.relative(this.realWorkspaceDir, this.sessions.get(opened.docId)?.projection.originalPath ?? opened.fileName) } });
      const modeNotice = args.mode === 'draft' && opened.mode !== 'draft'
        ? `Nie zmieniono trybu: tryb „draft” (bez śledzenia zmian) włącza wyłącznie prawnik w oknie TropWord; dokument jest w trybie „${opened.mode}”.`
        : undefined;
      this.appendLog(opened.docId, {
        tool: 'open_document',
        status: 'applied',
        summary: opened.externalChange
          ? `Otwarto ${opened.fileName} z ostrzeżeniem o zewnętrznej zmianie pliku „${opened.externalChange.fileName}” (tryb: ${opened.mode}, rev.${opened.docRevision})`
          : `Otwarto ${opened.fileName} (tryb: ${opened.mode}, rev.${opened.docRevision})`,
      });
      return {
        docId: opened.docId,
        fileName: opened.fileName,
        docRevision: opened.docRevision,
        mode: opened.mode,
        restoredFromCheckpoint: opened.restoredFromCheckpoint,
        ...(modeNotice ? { modeNotice } : {}),
        // R4g D10 (additive): the sentence the export refuses with, when the package has unusual namespace prefixes.
        ...(opened.snapshot.namespaceWarning ? { namespaceWarning: opened.snapshot.namespaceWarning } : {}),
        // R-WC2 (additive): reported when X.asystent.docx on disk differed from sidecar workingSha256 at open.
        ...(opened.snapshot.externalWorkingCopyWarning
          ? {
              externalWorkingCopyWarning: opened.snapshot.externalWorkingCopyWarning.message,
              externalWorkingCopyDetails: opened.snapshot.externalWorkingCopyWarning,
            }
          : {}),
        // R-WC1 (additive): reported when X.docx or X.asystent.docx changed on disk since the session was loaded.
        ...(opened.externalChange
          ? { externalChange: opened.externalChange.message, externalChangeFile: opened.externalChange.fileName }
          : {}),
        // R-WC5 (G4, additive): suspected default/variant author aliases and confirmed own aliases for this document.
        ...(opened.snapshot.authorAliasWarnings?.length ? { authorAliasWarnings: opened.snapshot.authorAliasWarnings } : {}),
        ...(opened.snapshot.confirmedAuthorAliases?.length ? { confirmedAuthorAliases: opened.snapshot.confirmedAuthorAliases } : {}),
        ...(() => {
          const openInstructionsCount = (opened.snapshot.lawyerInstructions ?? []).filter((t) => t.status === 'open').length;
          return openInstructionsCount > 0 ? { openInstructionsCount } : {};
        })(),
        anchorCount: opened.snapshot.anchors.length,
        trackedChangesCount: opened.snapshot.trackedChanges.length,
        commentsCount: opened.snapshot.comments.length,
      };
    }

    const docId = String(args.docId || this.activeDocId || '');
    const initialSession = this.sessions.get(docId);
    if (!initialSession) {
      return {
        status: 'rejected',
        reason: `nie zastosowano: brak otwartego dokumentu o docId="${docId}". Najpierw wywołaj open_document.`,
      };
    }

    if (toolName === 'inspect_document') {
      const snapshot = await this.snapshotOf(initialSession, 'full');
      const sectionFilter =
        typeof args.sectionFilter === 'string' && args.sectionFilter.trim()
          ? args.sectionFilter.trim().toLowerCase()
          : null;
      const includeTables = args.includeTables !== false;

      const filteredAnchors = snapshot.anchors.filter((a) => {
        if (!includeTables && a.kind === 'table_cell') return false;
        if (sectionFilter) {
          return (
            a.visibleText.toLowerCase().includes(sectionFilter) ||
            a.locationLabel.toLowerCase().includes(sectionFilter) ||
            a.anchorId.toLowerCase().includes(sectionFilter) ||
            (a.stableId?.toLowerCase().includes(sectionFilter) ?? false)
          );
        }
        return true;
      });

      // Zadania dla Asystenta (additive, never filtered by sectionFilter): 1A live selection + 1B open/proposed queue.
      const lawyerSelection = this.lawyerTasks.getActiveSelection(docId, snapshot.anchors);
      const activeInstructions = (snapshot.lawyerInstructions ?? []).filter(
        (task) => task.status === 'open' || task.status === 'proposed',
      );
      const openInstructionsCount = activeInstructions.filter((task) => task.status === 'open').length;

      return {
        docId: snapshot.docId,
        fileName: snapshot.fileName,
        docRevision: snapshot.docRevision,
        mode: snapshot.mode,
        anchors: filteredAnchors,
        // The browser reads this on start and on refresh; without it the export buttons
        // would be enabled for a file that the export is bound to refuse.
        clientExportBlockers: snapshot.clientExportBlockers ?? [],
        cleanExportBlockers: snapshot.cleanExportBlockers ?? snapshot.clientExportBlockers ?? [],
        // R4 (additive): the comments of the assistant the redline export would send, and its blockers when they stay in.
        assistantComments: snapshot.assistantComments ?? 0,
        ...(snapshot.clientExportBlockersWithComments ? { clientExportBlockersWithComments: snapshot.clientExportBlockersWithComments } : {}),
        // R4g B4 (additive): the hidden text of the package, when there is any.
        ...(snapshot.hiddenText ? { hiddenText: snapshot.hiddenText } : {}),
        // R-PDF-F (additive): fonts used in the document that are outside the bundled @stll/folio-fonts families (for PDF warnings).
        ...(snapshot.missingFonts && snapshot.missingFonts.length > 0 ? { missingFonts: snapshot.missingFonts } : {}),
        // R4i (additive): marks "internal" whose comment is not in the file.
        ...(snapshot.lostInternalMarks ? { lostInternalMarks: snapshot.lostInternalMarks } : {}),
        // R-WC2 (additive): warning when X.asystent.docx on disk differed from sidecar workingSha256 on load/reload.
        ...(snapshot.externalWorkingCopyWarning ? { externalWorkingCopyWarning: snapshot.externalWorkingCopyWarning } : {}),
        // R-WC5 (G4, additive): suspected default/variant author aliases and confirmed own aliases for this document.
        ...(snapshot.authorAliasWarnings?.length ? { authorAliasWarnings: snapshot.authorAliasWarnings } : {}),
        ...(snapshot.confirmedAuthorAliases?.length ? { confirmedAuthorAliases: snapshot.confirmedAuthorAliases } : {}),
        ...(lawyerSelection ? { lawyerSelection } : {}),
        ...(activeInstructions.length > 0 ? { lawyerInstructions: activeInstructions } : {}),
        ...(openInstructionsCount > 0 ? { openInstructionsCount } : {}),
        ...(lawyerSelection || activeInstructions.length > 0 ? { lawyerInstructionsNote: LAWYER_INSTRUCTIONS_NOTE } : {}),
        // R4h C (additive): the paragraphs of headers, footers, footnotes and endnotes, with their part. Read-only.
        ...(await this.storyAnchorsOf(initialSession).then((list) => list.length > 0 ? { storyAnchors: list } : {})),
        trackedChanges: snapshot.trackedChanges.map((change) => ({
          ...change, verificationDisplay: change.verifications.map(formatVerificationDisplay),
        })),
        comments: snapshot.comments.map((comment) => ({
          ...comment,
          verificationDisplay: comment.verifications?.map(formatVerificationDisplay),
          replies: comment.replies.map((reply) => ({
            ...reply, verificationDisplay: reply.verifications?.map(formatVerificationDisplay),
          })),
        })),
      };
    }

    return this.enqueueForDoc(docId, async () => {
      // D17 / m1: re-read session & model inside the queue so a queued reload/editorSave/reset/thread delete
      // that swapped `this.sessions` ahead of this call is always observed before pid resolution and validation.
      const session = this.sessions.get(docId);
      if (!session) {
        return {
          status: 'rejected',
          reason: `nie zastosowano: brak otwartego dokumentu o docId="${docId}". Najpierw wywołaj open_document.`,
        };
      }
      const model = session.projection;

      if (toolName === 'propose_batch') {
        return this.executeProposeBatch(docId, session, args, author, guard);
      }

      // PROP-08 / A16: an optional expectedDocRevision pins the version the proposal was written against.
      const proposal = ['propose_edit', 'propose_insert_paragraph', 'propose_comment'].includes(toolName);
      if (proposal && args.expectedDocRevision !== undefined && typeof args.expectedDocRevision !== 'number') {
        const kind = args.expectedDocRevision === null ? 'null' : typeof args.expectedDocRevision;
        const reason = `nie zastosowano: expectedDocRevision musi być liczbą, a otrzymano wartość typu ${kind} (sprawdzono typ wartości); odczytaj dokument ponownie (inspect_document).`;
        this.appendLog(docId, { tool: toolName, status: 'rejected', summary: `Odrzucono ${toolName}: expectedDocRevision nie jest liczbą.`, reason });
        return { status: 'rejected', reason };
      }
      if (
        ['propose_edit', 'propose_insert_paragraph', 'propose_comment'].includes(toolName) &&
        typeof args.expectedDocRevision === 'number' &&
        args.expectedDocRevision !== model.docRevision
      ) {
        const reason = `nie zastosowano: propozycja dotyczy wersji ${args.expectedDocRevision} dokumentu, a dokument ma wersję ${model.docRevision} (sprawdzono wyłącznie numer wersji docRevision); odczytaj dokument ponownie (inspect_document).`;
        this.appendLog(docId, { tool: toolName, status: 'rejected', summary: `Odrzucono ${toolName}: nieaktualna wersja dokumentu.`, reason });
        return { status: 'rejected', reason };
      }

      // D17: resolve permanent paragraph id (`pid_<8 hex>`) once at the hub door, before story, caret, or validator checks.
      let resolvedArgs = args;
      if (proposal) {
        const resolved = await this.resolveProposalAnchorArgs(
          docId,
          session,
          toolName as 'propose_edit' | 'propose_insert_paragraph' | 'propose_comment',
          args,
        );
        if (!resolved.ok) {
          this.appendLog(docId, {
            tool: toolName,
            status: 'rejected',
            anchorId: resolved.rawAnchor,
            summary: `Odrzucono ${toolName} dla ${resolved.rawAnchor || '(brak identyfikatora)'}`,
            reason: resolved.reason,
          });
          return { status: 'rejected', reason: resolved.reason };
        }
        resolvedArgs = resolved.args;
      }

      // R4h C: an anchor in a header, a footer or a note is read through inspect_document; a proposal on it is refused with the part named.
      if (proposal) {
        const stories = await this.storyAnchorsOf(session);
        const storyTarget = toolName === 'propose_insert_paragraph'
          ? String(resolvedArgs.afterAnchorId || resolvedArgs.anchorId || '')
          : String(resolvedArgs.anchorId || '');
        const refusal = stories.length > 0 ? storyAnchorRefusal(stories, storyTarget, toolName as 'propose_edit', 'folio') : null;
        if (refusal) {
          this.appendLog(docId, { tool: toolName, status: 'rejected', anchorId: storyTarget, summary: `Odrzucono ${toolName} w ${storyTarget}: kotwica w nagłówku, stopce lub przypisie.`, reason: refusal });
          return { status: 'rejected', reason: refusal };
        }
      }

      // R3p B3a: the caret and unsaved-paragraph check is made here, when the operation is applied (the queue ran the
      // operations before it), against the paragraphs the arguments resolve to in the current bytes.
      if (guard.ack) {
        const editing = await this.editingRefusal(docId, toolName, resolvedArgs, guard.ack);
        if (editing) return editing;
      }

      if (toolName === 'propose_edit') {
        const input: ProposeEditInput = {
          docId,
          anchorId: String(resolvedArgs.anchorId || ''),
          oldText: typeof resolvedArgs.oldText === 'string' ? resolvedArgs.oldText : '',
          newText: typeof resolvedArgs.newText === 'string' ? resolvedArgs.newText : '',
          occurrence: typeof resolvedArgs.occurrence === 'number' ? resolvedArgs.occurrence : undefined,
          prefix: typeof resolvedArgs.prefix === 'string' ? resolvedArgs.prefix : undefined,
          suffix: typeof resolvedArgs.suffix === 'string' ? resolvedArgs.suffix : undefined,
          reason: String(resolvedArgs.reason || ''),
          legalBasis: Array.isArray(resolvedArgs.legalBasis)
            ? resolvedArgs.legalBasis.map(String)
            : undefined,
          verifications: Array.isArray(resolvedArgs.verifications)
            ? (resolvedArgs.verifications as CitationVerification[])
            : undefined,
          author,
        };

        const validation = validateProposeEdit(model, input);
        if (!validation.ok) {
          this.appendLog(docId, {
            tool: 'propose_edit',
            status: 'rejected',
            anchorId: input.anchorId,
            summary: `Odrzucono edycję w ${input.anchorId || '(brak kotwicy)'}`,
            reason: validation.reason,
          });
          return { status: 'rejected', reason: validation.reason };
        }

        const result = await this.guarded(session, () => session.proposeEdit(validation.command));
        if (result.status === 'applied') {
          // R2e: an edit folio writes untracked (draft mode) leaves no markup to discount, so the foreign comment
          // guard gets its own place and length change; a marker may shift by exactly that. A tracked edit (folio in
          // review mode) is discounted by its markup as before.
          const { anchorId, matchStart, matchEnd, newText } = validation.command;
          const untracked = session.projection.mode === 'draft';
          const blocked = await this.commitSession(session, [], untracked
            ? editOf(anchorId, matchStart, matchEnd, newText)
            : undefined);
          if (blocked) return { status: 'rejected', reason: blocked };
          const linkOutcome = this.lawyerTasks.linkProposal(docId, resolvedArgs.instructionIds, {
            kind: 'change',
            id: result.changeId ?? `draft:${validation.command.anchorId}:${model.docRevision}`,
            docRevision: model.docRevision,
            outcome: result.changeId ? 'pending' : 'accepted',
          });
          if (linkOutcome.changed) this.persistSession(session);
          this.appendLog(docId, {
            tool: 'propose_edit',
            status: 'applied',
            anchorId: validation.command.anchorId,
            summary: `Zaproponowano zmianę w ${validation.command.anchorId}`,
            reason: validation.command.reason,
            legalBasis: validation.command.legalBasis,
            needsVerification: validation.command.needsVerification,
            detectedCitations: validation.command.detectedCitations,
            verifications: validation.command.verifications,
          });
          const snapshot = await this.snapshotOf(session);
          const audit = this.auditFor(docId, model);
          this.audits.set(docId, audit);
          this.emitState(docId, model, snapshot, audit);
          return {
            ...result,
            ...(linkOutcome.linkedInstructionIds.length > 0 ? { linkedInstructionIds: linkOutcome.linkedInstructionIds } : {}),
            ...(linkOutcome.instructionWarnings.length > 0 ? { instructionWarnings: linkOutcome.instructionWarnings } : {}),
          };
        }
        return result;
      }

      if (toolName === 'propose_insert_paragraph') {
        const input: ProposeInsertParagraphInput = {
          docId,
          afterAnchorId: String(resolvedArgs.afterAnchorId || ''),
          text: typeof resolvedArgs.text === 'string' ? resolvedArgs.text : '',
          style: resolvedArgs.style as ProposeInsertParagraphInput['style'],
          reason: String(resolvedArgs.reason || ''),
          legalBasis: Array.isArray(resolvedArgs.legalBasis)
            ? resolvedArgs.legalBasis.map(String)
            : undefined,
          verifications: Array.isArray(resolvedArgs.verifications)
            ? (resolvedArgs.verifications as CitationVerification[])
            : undefined,
          author,
          ...(typeof resolvedArgs.afterText === 'string' ? { afterText: resolvedArgs.afterText } : {}),
        };

        const validation = validateInsertParagraph(model, input);
        if (!validation.ok) {
          this.appendLog(docId, {
            tool: 'propose_insert_paragraph',
            status: 'rejected',
            anchorId: input.afterAnchorId,
            summary: `Odrzucono nowy akapit po ${input.afterAnchorId}`,
            reason: validation.reason,
          });
          return { status: 'rejected', reason: validation.reason };
        }

        const result = await this.guarded(session, () => session.proposeInsertParagraph(validation.command));
        if (result.status === 'applied') {
          // R5b-E (E2): folio writes the new paragraph untracked in draft mode; the foreign comment guard is told which
          // paragraph is new, so its mark is not read as a paragraph added elsewhere.
          const untracked = session.projection.mode === 'draft' && result.anchorId;
          const blocked = await this.commitSession(session, [], untracked
            ? { anchorId: result.anchorId!, start: 0, end: 0, delta: 0, newParagraph: true }
            : undefined);
          if (blocked) return { status: 'rejected', reason: blocked };
          const linkOutcome = this.lawyerTasks.linkProposal(docId, resolvedArgs.instructionIds, {
            kind: 'change',
            id: result.changeId ?? `draft:${result.anchorId ?? validation.command.afterAnchorId}:${model.docRevision}`,
            docRevision: model.docRevision,
            outcome: result.changeId ? 'pending' : 'accepted',
          });
          if (linkOutcome.changed) this.persistSession(session);
          this.appendLog(docId, {
            tool: 'propose_insert_paragraph',
            status: 'applied',
            anchorId: result.anchorId,
            summary: `Wstawiono nową klauzulę (${result.anchorId}) po ${validation.command.afterAnchorId}`,
            reason: validation.command.reason,
            legalBasis: validation.command.legalBasis,
            needsVerification: validation.command.needsVerification,
            detectedCitations: validation.command.detectedCitations,
            verifications: validation.command.verifications,
          });
          const snapshot = await this.snapshotOf(session);
          const audit = this.auditFor(docId, model);
          this.audits.set(docId, audit);
          this.emitState(docId, model, snapshot, audit);
          return {
            ...result,
            ...(linkOutcome.linkedInstructionIds.length > 0 ? { linkedInstructionIds: linkOutcome.linkedInstructionIds } : {}),
            ...(linkOutcome.instructionWarnings.length > 0 ? { instructionWarnings: linkOutcome.instructionWarnings } : {}),
          };
        }
        return result;
      }

      if (toolName === 'propose_comment') {
        const input: ProposeCommentInput = {
          docId,
          anchorId: String(resolvedArgs.anchorId || ''),
          quote: typeof resolvedArgs.quote === 'string' ? resolvedArgs.quote : '',
          body: typeof resolvedArgs.body === 'string' ? resolvedArgs.body : '',
          replyToCommentId:
            typeof resolvedArgs.replyToCommentId === 'string' ? resolvedArgs.replyToCommentId : undefined,
          category: resolvedArgs.category as ProposeCommentInput['category'],
          legalBasis: Array.isArray(resolvedArgs.legalBasis)
            ? resolvedArgs.legalBasis.map(String)
            : undefined,
          verifications: Array.isArray(resolvedArgs.verifications)
            ? (resolvedArgs.verifications as CitationVerification[])
            : undefined,
          author,
        };

        const validation = validateProposeComment(model, input);
        if (!validation.ok) {
          this.appendLog(docId, {
            tool: 'propose_comment',
            status: 'rejected',
            anchorId: input.anchorId,
            summary: `Odrzucono komentarz w ${input.anchorId}`,
            reason: validation.reason,
          });
          return { status: 'rejected', reason: validation.reason };
        }

        const result = await this.guarded(session, () => session.proposeComment(validation.command));
        if (result.status === 'applied') {
          const blocked = await this.commitSession(session, []);
          if (blocked) return { status: 'rejected', reason: blocked };
          const hasInstructionIds = Array.isArray(resolvedArgs.instructionIds) && resolvedArgs.instructionIds.length > 0;
          const preLinkSnap = hasInstructionIds && result.commentId ? await this.snapshotOf(session, 'none') : null;
          const linkedCommentId = result.commentId && preLinkSnap
            ? this.resolveLinkedCommentId(preLinkSnap, result.commentId)
            : result.commentId ?? `comment:${validation.command.anchorId}:${model.docRevision}`;
          const linkOutcome = this.lawyerTasks.linkProposal(docId, resolvedArgs.instructionIds, {
            kind: 'comment',
            id: linkedCommentId,
            docRevision: model.docRevision,
          });
          if (linkOutcome.changed) this.persistSession(session);
          this.appendLog(docId, {
            tool: 'propose_comment',
            status: 'applied',
            anchorId: validation.command.anchorId,
            summary: validation.command.replyToCommentId
              ? `Dodano odpowiedź w wątku ${validation.command.replyToCommentId}`
              : `Dodano komentarz (${validation.command.category}) w ${validation.command.anchorId}`,
            legalBasis: validation.command.legalBasis,
            needsVerification: validation.command.needsVerification,
            detectedCitations: validation.command.detectedCitations,
            verifications: validation.command.verifications,
          });
          const snapshot = await this.snapshotOf(session);
          const audit = this.auditFor(docId, model);
          this.audits.set(docId, audit);
          this.emitState(docId, model, snapshot, audit);
          return {
            ...result,
            ...(linkOutcome.linkedInstructionIds.length > 0 ? { linkedInstructionIds: linkOutcome.linkedInstructionIds } : {}),
            ...(linkOutcome.instructionWarnings.length > 0 ? { instructionWarnings: linkOutcome.instructionWarnings } : {}),
          };
        }
        return result;
      }

      if (toolName === 'run_legal_audit') {
        const checks = Array.isArray(args.checks)
          ? (args.checks.filter((c) =>
              ['definitions', 'cross_refs', 'citations', 'pre_send'].includes(String(c))
            ) as AuditCheckType[])
          : (['definitions', 'cross_refs', 'citations', 'pre_send'] as AuditCheckType[]);
        const includeOrphanSpaces = args.includeOrphanSpaces === true;

        const audit = this.auditFor(
          docId,
          model,
          checks.length > 0 ? checks : undefined,
          includeOrphanSpaces ? { includeOrphanSpaces: true } : undefined
        );
        this.audits.set(docId, audit);
        this.appendLog(docId, {
          tool: 'run_legal_audit',
          status: 'applied',
          summary: `Audyt prawniczy: wykryto ${audit.summary.total} uwag (definicje: ${audit.summary.definitions}, odesłania: ${audit.summary.crossRefs}, cytowania: ${audit.summary.citations}, przed wysłaniem: ${audit.summary.preSend ?? 0}).`,
        });
        this.emit({ type: 'audit:report', docId, payload: audit });
        return audit;
      }

      if (toolName === 'apply_typography') {
        const scope: TypographyScope =
          args.scope === 'full_clean_no_track_changes'
            ? 'full_clean_no_track_changes'
            : 'new_changes_only';
        if (scope === 'full_clean_no_track_changes' && model.mode !== 'draft') {
          // Checked: only the scope and the document's mode, which only the lawyer switches (A20 / PROP-11).
          const reason = `nie zastosowano: typografia całego dokumentu bez śledzenia zmian (full_clean_no_track_changes) wymaga trybu „draft”, który włącza wyłącznie prawnik w oknie TropWord; dokument jest w trybie „${model.mode}”.`;
          this.appendLog(docId, { tool: 'apply_typography', status: 'rejected', summary: 'Nie zastosowano typografii.', reason });
          return { status: 'rejected', reason, updatedSegments: 0, docRevision: model.docRevision };
        }
        if (!isPolishDocument(model)) {
          const reason = 'nie zastosowano: dokument nie jest po polsku, a apply_typography stosuje polskie zasady (cudzysłowy „…”, twarde spacje po a, i, o, u, w, z); dokument się nie zmienił.';
          this.appendLog(docId, { tool: 'apply_typography', status: 'rejected', summary: 'Nie zastosowano typografii.', reason });
          return { status: 'rejected', reason, updatedSegments: 0, docRevision: model.docRevision };
        }
        const res = await this.guarded(session, () => session.applyTypography(scope));
        if (res.status === 'rejected') {
          this.appendLog(docId, {
            tool: 'apply_typography',
            status: 'rejected',
            summary: 'Nie zastosowano typografii.',
            reason: res.reason,
          });
          return res;
        }
        // R5b-F (F3): without tracking (draft mode) the typography replaces plain characters one for one; the guard
        // allows that and nothing else (every marker keeps its place among the characters).
        const untracked = scope === 'full_clean_no_track_changes' && model.mode === 'draft';
        const blocked = await this.commitSession(session, [], untracked ? TYPOGRAPHY_SUBSTITUTIONS : undefined);
        if (blocked) {
          return { status: 'rejected', reason: blocked, updatedSegments: 0, docRevision: model.docRevision };
        }

        this.appendLog(docId, {
          tool: 'apply_typography',
          status: 'applied',
          summary: `Zastosowano polską typografię (${scope}, zaktualizowano segmentów: ${res.updatedSegments}).`,
        });
        const snapshot = await this.snapshotOf(session);
        const audit = this.auditFor(docId, model);
        this.audits.set(docId, audit);
        this.emitState(docId, model, snapshot, audit);
        return res;
      }

      if (toolName === 'save_working_copy') {
        let saved: Awaited<ReturnType<LexDocxHubService['saveWorkingCopy']>>;
        try {
          saved = await this.saveWorkingCopy(docId);
        } catch (error) {
          if (error instanceof ForeignInvariantError) return { status: 'rejected', reason: error.message };
          throw error;
        }
        this.appendLog(docId, {
          tool: 'save_working_copy',
          status: 'applied',
          summary: `Zapisano zweryfikowaną kopię roboczą ${saved.workingFileName} (rev.${saved.docRevision}).`,
        });
        const snapshot = await this.snapshotOf(session);
        const audit = this.auditFor(docId, model);
        this.emitState(docId, model, snapshot, audit);
        return saved;
      }

      return {
        status: 'rejected',
        reason: `nie zastosowano: nieznane narzędzie MCP "${toolName}"`,
      };
    });
  }

  /**
   * D18: additive 9th MCP tool `propose_batch` — validates all steps upfront (all-or-nothing), enforces v1
   * conflict rules and window caret/unsaved guards over the union of targets, applies in a single folio batch
   * commit (with one `writeVerifiedCopy`, one `snapshotOf`/`auditFor`/`emitState`, `docRevision + 1`),
   * and logs one activity entry per step.
   */
  private async executeProposeBatch(
    docId: string,
    session: EngineSession,
    args: Record<string, unknown>,
    author: string,
    guard: EditorFlushGuard,
  ): Promise<ProposeBatchResult> {
    const MAX_BATCH_STEPS = 50;
    const VALID_STEP_TOOLS = new Set<ProposeBatchStepTool>([
      'propose_edit',
      'propose_comment',
      'propose_insert_paragraph',
    ]);
    const model = session.projection;

    const stripPrefix = (text: string) => text.replace(/^nie zastosowano:\s*/i, '');
    const formatStepIds = (ids: readonly string[]) => {
      const quoted = ids.map((id) => `„${id}”`);
      if (quoted.length <= 1) return quoted[0] ?? '';
      if (quoted.length === 2) return `${quoted[0]} i ${quoted[1]}`;
      return `${quoted.slice(0, -1).join(', ')} i ${quoted[quoted.length - 1]}`;
    };
    const insertedSameBatchReason = (stepId: string) =>
      `nie zastosowano: krok „${stepId}” odwołuje się do akapitu dodanego w tej samej partii (sprawdzono kotwice względem dokumentu przed partią); wyślij to w osobnym wywołaniu, używając zwróconego stableId.`;

    if (!Array.isArray(args.steps) || args.steps.length === 0) {
      const reason =
        'nie zastosowano: partia musi zawierać co najmniej jeden krok w polu steps (sprawdzono pole steps); podaj od 1 do 50 kroków. Dokument się nie zmienił.';
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: 'Odrzucono partię propozycji: pusta lista kroków.',
        reason,
      });
      return { status: 'rejected', docRevision: model.docRevision, reason, steps: [] };
    }

    const rawSteps = args.steps as unknown[];
    const stepMeta = rawSteps.map((raw, index) => {
      const obj = raw && typeof raw === 'object' ? (raw as Record<string, unknown>) : null;
      const stepId = obj && typeof obj.stepId === 'string' && obj.stepId.trim() ? obj.stepId.trim() : `#${index + 1}`;
      const tool = obj && typeof obj.tool === 'string' ? obj.tool : '';
      const stepArgs = obj && obj.args && typeof obj.args === 'object' && !Array.isArray(obj.args)
        ? (obj.args as Record<string, unknown>)
        : null;
      const rawAnchor = stepArgs
        ? (tool === 'propose_insert_paragraph'
          ? (typeof stepArgs.afterAnchorId === 'string' ? stepArgs.afterAnchorId : '')
          : (typeof stepArgs.anchorId === 'string' ? stepArgs.anchorId : ''))
        : '';
      return { raw: obj, stepId, hasValidStepId: Boolean(obj && typeof obj.stepId === 'string' && obj.stepId.trim()), index, tool, stepArgs, rawAnchor, resolvedAnchor: rawAnchor };
    });

    const buildNotAppliedSteps = (errorsByIndex: ReadonlyMap<number, string> = new Map()): BatchStepResult[] =>
      stepMeta.map((m) => {
        const err = errorsByIndex.get(m.index);
        const anchor = m.resolvedAnchor || m.rawAnchor;
        return {
          stepId: m.stepId,
          index: m.index,
          tool: m.tool,
          status: err ? 'rejected' : 'not_applied',
          ...(anchor ? { anchorId: anchor } : {}),
          ...(err ? { reason: err } : {}),
        };
      });

    if (rawSteps.length > MAX_BATCH_STEPS) {
      const reason = `nie zastosowano: partia ma ${polishCount(rawSteps.length, 'krok', 'kroki', 'kroków')}, a limit wynosi ${MAX_BATCH_STEPS} (sprawdzono liczbę elementów steps); podziel ją na kilka wywołań. Dokument się nie zmienił.`;
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: `Odrzucono partię propozycji (${rawSteps.length} kroków > limit ${MAX_BATCH_STEPS}).`,
        reason,
      });
      return { status: 'rejected', docRevision: model.docRevision, reason, steps: buildNotAppliedSteps() };
    }

    if (args.expectedDocRevision !== undefined && typeof args.expectedDocRevision !== 'number') {
      const kind = args.expectedDocRevision === null ? 'null' : typeof args.expectedDocRevision;
      const reason = `nie zastosowano: expectedDocRevision musi być liczbą, a otrzymano wartość typu ${kind} (sprawdzono typ wartości); odczytaj dokument ponownie (inspect_document).`;
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: 'Odrzucono propose_batch: expectedDocRevision nie jest liczbą.',
        reason,
      });
      return { status: 'rejected', docRevision: model.docRevision, reason, steps: buildNotAppliedSteps() };
    }

    if (typeof args.expectedDocRevision === 'number' && args.expectedDocRevision !== model.docRevision) {
      const reason = `nie zastosowano: propozycja dotyczy wersji ${args.expectedDocRevision} dokumentu, a dokument ma wersję ${model.docRevision} (sprawdzono wyłącznie numer wersji docRevision); odczytaj dokument ponownie (inspect_document).`;
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: 'Odrzucono propose_batch: nieaktualna wersja dokumentu.',
        reason,
      });
      return { status: 'rejected', docRevision: model.docRevision, reason, steps: buildNotAppliedSteps() };
    }

    const stories = await this.storyAnchorsOf(session);
    let maxBodyParaNum = 0;
    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        const m = /^p_(\d+)$/.exec(block.anchorId);
        if (m) maxBodyParaNum = Math.max(maxBodyParaNum, Number(m[1]));
      }
    }

    const stepErrors = new Map<number, string>();
    const setStepError = (index: number, reason: string) => {
      if (!stepErrors.has(index)) stepErrors.set(index, reason);
    };

    const seenStepIds = new Map<string, number>();
    const priorInserts: Array<{ stepId: string; index: number; afterBodyNum: number | null; text: string }> = [];
    const resolvedStepArgs = new Map<number, { index: number; tool: ProposeBatchStepTool; args: Record<string, unknown> }>();
    const validatedSteps: ValidatedBatchStep[] = [];
    type TargetKey = { key: string; kind: 'paragraph' | 'table_slot' | 'comment_thread'; label: string };
    const targetsByStep = new Map<number, { stepId: string; targets: TargetKey[] }>();

    const paraLabel = (anchorId: string) =>
      findParagraphByAnchor(model.blocks, anchorId)?.paragraph.stableId ?? anchorId;

    const resolveCommentThreadRoot = (commentId: string): string => {
      const thread = model.comments.find(
        (t) => t.id === commentId || t.replies.some((r) => r.id === commentId),
      );
      return thread?.id ?? commentId;
    };

    // Document-order paragraphs for detecting whole-paragraph deletion of the last body paragraph
    // (folio deletes the last paragraph by also marking the previous paragraph's mark as deleted).
    const allDocParas: ParagraphBlock[] = [];
    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        allDocParas.push(block);
      } else if (block.kind === 'table') {
        for (const row of block.rows) {
          for (const cell of row.cells) {
            for (const para of cell.paragraphs) allDocParas.push(para);
          }
        }
      }
    }
    const lastDocPara = allDocParas.at(-1);
    const prevOfLastDocPara = allDocParas.length >= 2 ? allDocParas.at(-2) : undefined;

    const referencesPriorInsertId = (rawAnchor: string): boolean => {
      if (!rawAnchor || priorInserts.length === 0) return false;
      for (const ins of priorInserts) {
        if (
          rawAnchor === ins.stepId ||
          rawAnchor === `$${ins.stepId}` ||
          rawAnchor === `\${${ins.stepId}}` ||
          rawAnchor === `step:${ins.stepId}`
        ) {
          return true;
        }
      }
      const m = /^p_(\d+)$/.exec(rawAnchor);
      if (m) {
        const num = Number(m[1]);
        if (num > maxBodyParaNum && num <= maxBodyParaNum + priorInserts.length) return true;
      }
      return false;
    };

    for (const m of stepMeta) {
      if (!m.raw) {
        setStepError(m.index, 'nie zastosowano: element kroku w steps musi być obiektem.');
        continue;
      }
      if (!m.hasValidStepId) {
        setStepError(m.index, 'nie zastosowano: brak wymaganego identyfikatora kroku (stepId).');
        continue;
      }
      if (seenStepIds.has(m.stepId)) {
        setStepError(
          m.index,
          `nie zastosowano: powtórzony identyfikator kroku „${m.stepId}” (sprawdzono unikalność stepId w partii); każdy krok musi mieć unikalny stepId.`,
        );
        continue;
      }
      seenStepIds.set(m.stepId, m.index);

      if (!VALID_STEP_TOOLS.has(m.tool as ProposeBatchStepTool)) {
        setStepError(
          m.index,
          `nie zastosowano: nieobsługiwane narzędzie kroku „${m.tool || '(brak)'}” (dozwolone: propose_edit, propose_comment, propose_insert_paragraph).`,
        );
        continue;
      }
      const stepTool = m.tool as ProposeBatchStepTool;
      if (!m.stepArgs) {
        setStepError(m.index, 'nie zastosowano: brak obiektu argumentów (args) dla kroku.');
        continue;
      }
      if (Object.prototype.hasOwnProperty.call(m.stepArgs, 'author')) {
        setStepError(m.index, 'nie zastosowano: narzędzie MCP otrzymało pole author.');
        continue;
      }

      const isReply = stepTool === 'propose_comment' && typeof m.stepArgs.replyToCommentId === 'string' && m.stepArgs.replyToCommentId.trim().length > 0;
      if (!isReply && referencesPriorInsertId(m.rawAnchor)) {
        setStepError(m.index, insertedSameBatchReason(m.stepId));
        continue;
      }

      const argsWithRevision: Record<string, unknown> = {
        ...m.stepArgs,
        ...(args.expectedDocRevision !== undefined ? { expectedDocRevision: args.expectedDocRevision } : {}),
      };
      const resolved = await this.resolveProposalAnchorArgs(docId, session, stepTool, argsWithRevision);
      if (!resolved.ok) {
        setStepError(m.index, resolved.reason);
        continue;
      }
      const resolvedArgs = resolved.args;
      resolvedStepArgs.set(m.index, { index: m.index, tool: stepTool, args: resolvedArgs });
      const storyTarget = stepTool === 'propose_insert_paragraph'
        ? String(resolvedArgs.afterAnchorId || resolvedArgs.anchorId || '')
        : String(resolvedArgs.anchorId || '');
      m.resolvedAnchor = storyTarget;

      if (stories.length > 0) {
        const storyRef = storyAnchorRefusal(stories, storyTarget, stepTool, 'folio');
        if (storyRef) {
          setStepError(m.index, storyRef);
          continue;
        }
      }

      const matchesShiftedInsertText = (candidateText: string): boolean => {
        if (!candidateText || priorInserts.length === 0) return false;
        const pm = /^p_(\d+)$/.exec(storyTarget);
        if (!pm) return false;
        const num = Number(pm[1]);
        return priorInserts.some(
          (ins) =>
            ins.afterBodyNum !== null &&
            num > ins.afterBodyNum &&
            num <= ins.afterBodyNum + priorInserts.length &&
            ins.text.includes(candidateText),
        );
      };

      if (stepTool === 'propose_edit') {
        const input: ProposeEditInput = {
          docId,
          anchorId: String(resolvedArgs.anchorId || ''),
          oldText: typeof resolvedArgs.oldText === 'string' ? resolvedArgs.oldText : '',
          newText: typeof resolvedArgs.newText === 'string' ? resolvedArgs.newText : '',
          occurrence: typeof resolvedArgs.occurrence === 'number' ? resolvedArgs.occurrence : undefined,
          prefix: typeof resolvedArgs.prefix === 'string' ? resolvedArgs.prefix : undefined,
          suffix: typeof resolvedArgs.suffix === 'string' ? resolvedArgs.suffix : undefined,
          reason: String(resolvedArgs.reason || ''),
          legalBasis: Array.isArray(resolvedArgs.legalBasis) ? resolvedArgs.legalBasis.map(String) : undefined,
          verifications: Array.isArray(resolvedArgs.verifications) ? (resolvedArgs.verifications as CitationVerification[]) : undefined,
          author,
        };
        const validation = validateProposeEdit(model, input);
        if (!validation.ok) {
          if (validation.reason.includes('nie występuje') && matchesShiftedInsertText(input.oldText)) {
            setStepError(m.index, insertedSameBatchReason(m.stepId));
          } else {
            setStepError(m.index, validation.reason);
          }
          continue;
        }
        m.resolvedAnchor = validation.command.anchorId;
        validatedSteps.push({ stepId: m.stepId, index: m.index, tool: 'propose_edit', command: validation.command });
        const editKeys: TargetKey[] = [
          { key: `para:${validation.command.anchorId}`, kind: 'paragraph', label: paraLabel(validation.command.anchorId) },
        ];
        // D18 Major 2(a): deleting all text of the last body paragraph deletes the block by marking the
        // previous paragraph's mark as deleted, so claim the previous paragraph as a conflict key too.
        if (
          validation.command.newText === '' &&
          validation.command.matchStart === 0 &&
          /^p_\d+$/.test(validation.command.anchorId) &&
          lastDocPara &&
          validation.command.anchorId === lastDocPara.anchorId &&
          prevOfLastDocPara
        ) {
          const lastText = getNormalizedParagraphText(lastDocPara);
          if (validation.command.matchEnd === lastText.length && lastText.trim().length > 0) {
            editKeys.push({
              key: `para:${prevOfLastDocPara.anchorId}`,
              kind: 'paragraph',
              label: paraLabel(prevOfLastDocPara.anchorId),
            });
          }
        }
        targetsByStep.set(m.index, { stepId: m.stepId, targets: editKeys });
      } else if (stepTool === 'propose_insert_paragraph') {
        const input: ProposeInsertParagraphInput = {
          docId,
          afterAnchorId: String(resolvedArgs.afterAnchorId || ''),
          text: typeof resolvedArgs.text === 'string' ? resolvedArgs.text : '',
          style: resolvedArgs.style as ProposeInsertParagraphInput['style'],
          reason: String(resolvedArgs.reason || ''),
          legalBasis: Array.isArray(resolvedArgs.legalBasis) ? resolvedArgs.legalBasis.map(String) : undefined,
          verifications: Array.isArray(resolvedArgs.verifications) ? (resolvedArgs.verifications as CitationVerification[]) : undefined,
          author,
          ...(typeof resolvedArgs.afterText === 'string' ? { afterText: resolvedArgs.afterText } : {}),
        };
        const validation = validateInsertParagraph(model, input);
        if (!validation.ok) {
          if (
            validation.reason.includes('nie zawiera tekstu afterText') &&
            typeof input.afterText === 'string' &&
            matchesShiftedInsertText(input.afterText.trim())
          ) {
            setStepError(m.index, insertedSameBatchReason(m.stepId));
          } else {
            setStepError(m.index, validation.reason);
          }
          continue;
        }
        m.resolvedAnchor = validation.command.afterAnchorId;
        validatedSteps.push({ stepId: m.stepId, index: m.index, tool: 'propose_insert_paragraph', command: validation.command });
        const afterBodyMatch = /^p_(\d+)$/.exec(validation.command.afterAnchorId);
        priorInserts.push({
          stepId: m.stepId,
          index: m.index,
          afterBodyNum: afterBodyMatch ? Number(afterBodyMatch[1]) : null,
          text: validation.command.text,
        });
        const keys: TargetKey[] = [];
        if (/^tbl_\d+$/.test(validation.command.afterAnchorId)) {
          keys.push({ key: `slot:${validation.command.afterAnchorId}`, kind: 'table_slot', label: validation.command.afterAnchorId });
          const tblIdx = model.blocks.findIndex(
            (b) => b.kind === 'table' && b.tableId === validation.command.afterAnchorId,
          );
          const nextBlock = tblIdx >= 0 ? model.blocks[tblIdx + 1] : undefined;
          if (nextBlock?.kind === 'paragraph') {
            keys.push({ key: `para:${nextBlock.anchorId}`, kind: 'paragraph', label: paraLabel(nextBlock.anchorId) });
          }
        } else {
          keys.push({ key: `para:${validation.command.afterAnchorId}`, kind: 'paragraph', label: paraLabel(validation.command.afterAnchorId) });
        }
        targetsByStep.set(m.index, { stepId: m.stepId, targets: keys });
      } else {
        const input: ProposeCommentInput = {
          docId,
          anchorId: String(resolvedArgs.anchorId || ''),
          quote: typeof resolvedArgs.quote === 'string' ? resolvedArgs.quote : '',
          body: typeof resolvedArgs.body === 'string' ? resolvedArgs.body : '',
          replyToCommentId: typeof resolvedArgs.replyToCommentId === 'string' ? resolvedArgs.replyToCommentId : undefined,
          category: resolvedArgs.category as ProposeCommentInput['category'],
          legalBasis: Array.isArray(resolvedArgs.legalBasis) ? resolvedArgs.legalBasis.map(String) : undefined,
          verifications: Array.isArray(resolvedArgs.verifications) ? (resolvedArgs.verifications as CitationVerification[]) : undefined,
          author,
        };
        const validation = validateProposeComment(model, input);
        if (!validation.ok) {
          if (validation.reason.includes('nie występuje') && matchesShiftedInsertText(input.quote)) {
            setStepError(m.index, insertedSameBatchReason(m.stepId));
          } else {
            setStepError(m.index, validation.reason);
          }
          continue;
        }
        m.resolvedAnchor = validation.command.anchorId;
        validatedSteps.push({ stepId: m.stepId, index: m.index, tool: 'propose_comment', command: validation.command });
        const keys: TargetKey[] = [];
        if (validation.command.replyToCommentId) {
          const threadRoot = resolveCommentThreadRoot(validation.command.replyToCommentId);
          keys.push({
            key: `thread:${threadRoot}`,
            kind: 'comment_thread',
            label: threadRoot,
          });
        }
        if (validation.command.anchorId) {
          keys.push({
            key: `para:${validation.command.anchorId}`,
            kind: 'paragraph',
            label: paraLabel(validation.command.anchorId),
          });
        }
        targetsByStep.set(m.index, { stepId: m.stepId, targets: keys });
      }
    }

    // Conflict rules v1: group by target key (comment threads & table slots first, then paragraphs).
    const keyGroups = new Map<string, { kind: TargetKey['kind']; label: string; members: Array<{ index: number; stepId: string }> }>();
    for (const [index, entry] of targetsByStep) {
      for (const target of entry.targets) {
        const existing = keyGroups.get(target.key);
        if (existing) existing.members.push({ index, stepId: entry.stepId });
        else keyGroups.set(target.key, { kind: target.kind, label: target.label, members: [{ index, stepId: entry.stepId }] });
      }
    }

    const conflictReasons: string[] = [];
    const orderedGroups = [...keyGroups.values()].sort((a, b) => {
      const rank = (k: TargetKey['kind']) => (k === 'comment_thread' ? 0 : k === 'table_slot' ? 1 : 2);
      return rank(a.kind) - rank(b.kind);
    });
    const primaryConflictedSteps = new Set<number>();
    for (const group of orderedGroups) {
      if (group.members.length < 2) continue;
      if (group.kind === 'paragraph' && group.members.every((m) => primaryConflictedSteps.has(m.index))) {
        continue;
      }
      const ids = group.members.map((m) => m.stepId);
      let msg: string;
      if (group.kind === 'comment_thread') {
        msg = `nie zastosowano: kroki ${formatStepIds(ids)} dotyczą tego samego wątku komentarza ${group.label} (sprawdzono wątki i akapity docelowe wszystkich kroków); w jednej partii dozwolona jest jedna operacja na wątek lub akapit — połącz kroki albo rozdziel je na dwa wywołania. Dokument się nie zmienił.`;
        for (const member of group.members) primaryConflictedSteps.add(member.index);
      } else if (group.kind === 'table_slot') {
        msg = `nie zastosowano: kroki ${formatStepIds(ids)} wstawiają akapit w to samo miejsce po ${group.label} (sprawdzono miejsca wstawienia wszystkich kroków); w jednej partii dozwolone jest jedno wstawienie w to samo miejsce — rozdziel je na dwa wywołania. Dokument się nie zmienił.`;
        for (const member of group.members) primaryConflictedSteps.add(member.index);
      } else {
        msg = `nie zastosowano: kroki ${formatStepIds(ids)} dotyczą tego samego akapitu ${group.label} (sprawdzono akapity docelowe wszystkich kroków); w jednej partii dozwolona jest jedna operacja na akapit — połącz kroki albo rozdziel je na dwa wywołania. Dokument się nie zmienił.`;
      }
      conflictReasons.push(msg);
      for (const member of group.members) setStepError(member.index, msg);
    }

    // Window caret / unsaved refusal checked ONCE over the union of resolved target paragraphs.
    let windowRefusalReason: string | null = null;
    const preWindowErrorCount = stepErrors.size;
    if (guard.ack && resolvedStepArgs.size > 0) {
      const ack = guard.ack;
      const caret = ack.caretParaIds ?? [];
      const bytes = await withParaIds(session.lastGoodBytes);
      const stepTargets = await agentTargetParagraphsByStep(bytes, [...resolvedStepArgs.values()], model.comments);
      const caretAnchors = caret.length ? await anchorsForParaIds(bytes, caret) : [];
      const pendingAnchors = ack.pendingParaIds.length ? await anchorsForParaIds(bytes, ack.pendingParaIds) : [];
      const allCaretHits = new Set<string>();
      const allPendingHits = new Set<string>();
      for (const [index, targets] of stepTargets) {
        const atCaret = caretAnchors.length ? anchorsOverlap(caretAnchors, targets) : [];
        if (atCaret.length > 0) {
          for (const a of atCaret) allCaretHits.add(a);
          setStepError(index, caretParagraphMessage(atCaret));
          continue;
        }
        const atPending = pendingAnchors.length ? anchorsOverlap(pendingAnchors, targets) : [];
        if (atPending.length > 0) {
          for (const a of atPending) allPendingHits.add(a);
          setStepError(index, editingFragmentMessage(atPending));
        }
      }
      if (allCaretHits.size > 0) {
        windowRefusalReason = caretParagraphMessage([...allCaretHits]);
      } else if (allPendingHits.size > 0) {
        windowRefusalReason = editingFragmentMessage([...allPendingHits]);
      }
    }

    if (stepErrors.size > 0) {
      const stepsOut = buildNotAppliedSteps(stepErrors);
      const rejected = stepsOut.filter((s) => s.status === 'rejected');
      let topReason: string;
      if (preWindowErrorCount === 0 && windowRefusalReason) {
        topReason = windowRefusalReason;
      } else if (
        conflictReasons.length === 1 &&
        rejected.every((r) => r.reason === conflictReasons[0])
      ) {
        topReason = conflictReasons[0]!;
      } else if (rejected.length === 1) {
        const only = rejected[0]!;
        if (only.reason?.includes('odwołuje się do akapitu dodanego w tej samej partii')) {
          topReason = only.reason;
        } else {
          topReason = `nie zastosowano: krok „${only.stepId}” — ${stripPrefix(only.reason ?? '')} (sprawdzono kroki 1–${rawSteps.length} przed zapisem); popraw wskazane kroki i wyślij partię ponownie. Dokument się nie zmienił.`;
        }
      } else {
        const ids = rejected.map((r) => `„${r.stepId}”`).join(', ');
        topReason = `nie zastosowano: ${polishCount(rejected.length, 'krok nie przeszedł', 'kroki nie przeszły', 'kroków nie przeszło')} walidacji (${ids}; sprawdzono kroki 1–${rawSteps.length} przed zapisem); popraw wskazane kroki i wyślij partię ponownie. Dokument się nie zmienił.`;
      }
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: `Odrzucono partię propozycji (${rejected.length} z ${rawSteps.length} kroków).`,
        reason: topReason,
      });
      return { status: 'rejected', docRevision: model.docRevision, reason: topReason, steps: stepsOut };
    }

    // Apply all validated steps in one folio batch commit.
    const batchRes = await this.guarded(session, () => session.proposeBatch(validatedSteps));
    if (batchRes.status === 'rejected') {
      const errMap = new Map<number, string>();
      for (const e of batchRes.stepErrors ?? []) errMap.set(e.index, e.reason);
      const stepsOut = buildNotAppliedSteps(errMap);
      let topReason = batchRes.reason;
      if (batchRes.stepErrors && batchRes.stepErrors.length === 1) {
        const only = batchRes.stepErrors[0]!;
        topReason = `nie zastosowano: krok „${only.stepId}” — ${stripPrefix(only.reason)} (sprawdzono kroki 1–${rawSteps.length} przed zapisem); popraw wskazane kroki i wyślij partię ponownie. Dokument się nie zmienił.`;
      }
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: `Odrzucono partię propozycji na etapie silnika (${rawSteps.length} kroków).`,
        reason: topReason,
      });
      return { status: 'rejected', docRevision: model.docRevision, reason: topReason, steps: stepsOut };
    }

    // One verified write to disk (foreign invariant, XML checks, fsync, session.json).
    let draftEdit: OperationEdit | undefined;
    if (session.projection.mode === 'draft' && batchRes.draftEdits && batchRes.draftEdits.length > 0) {
      draftEdit = batchRes.draftEdits.length === 1
        ? batchRes.draftEdits[0]
        : { anchorId: '', start: 0, end: 0, delta: 0, batch: batchRes.draftEdits };
    }
    const blocked = await this.commitSession(session, [], draftEdit);
    if (blocked) {
      // saveWorkingCopy already rolled the session back to lastGoodBytes; optionally bisect in memory to name culprit.
      const culprit = validatedSteps.length === 1
        ? { index: validatedSteps[0]!.index, stepId: validatedSteps[0]!.stepId, reason: blocked }
        : await this.bisectBatchForeignViolation(docId, session, validatedSteps);
      const errMap = new Map<number, string>();
      if (culprit) errMap.set(culprit.index, culprit.reason);
      const topReason = culprit
        ? `nie zastosowano: krok „${culprit.stepId}” — ${stripPrefix(culprit.reason)} (sprawdzono strażników zmian innych autorów przed zapisem); popraw wskazane kroki i wyślij partię ponownie. Dokument się nie zmienił.`
        : blocked;
      this.appendLog(docId, {
        tool: 'propose_batch',
        status: 'rejected',
        summary: 'Odrzucono partię propozycji przez strażnika zapisu.',
        reason: topReason,
      });
      return {
        status: 'rejected',
        docRevision: model.docRevision,
        reason: topReason,
        steps: buildNotAppliedSteps(errMap),
      };
    }

    // Post-commit fail-open linking of batch steps to lawyer tasks (rollback-safe: never reached if commit failed).
    let anyTaskLinked = false;
    const preLinkSnap = batchRes.steps.some((_, i) => {
      const validated = validatedSteps[i]!;
      return validated.tool === 'propose_comment' && Array.isArray(resolvedStepArgs.get(validated.index)?.args.instructionIds);
    })
      ? await this.snapshotOf(session, 'none')
      : null;

    const linkedStepsOut: BatchStepResult[] = [];
    // Log one entry per step identically to N single proposals.
    for (let i = 0; i < batchRes.steps.length; i += 1) {
      const stepOut = batchRes.steps[i]!;
      const validated = validatedSteps[i]!;
      const rawStepInstructionIds = resolvedStepArgs.get(validated.index)?.args.instructionIds;
      const linkOutcome = validated.tool === 'propose_comment'
        ? this.lawyerTasks.linkProposal(docId, rawStepInstructionIds, {
            kind: 'comment',
            id: stepOut.commentId && preLinkSnap
              ? this.resolveLinkedCommentId(preLinkSnap, stepOut.commentId)
              : stepOut.commentId ?? `comment:${stepOut.anchorId ?? ''}:${model.docRevision}`,
            docRevision: model.docRevision,
          })
        : this.lawyerTasks.linkProposal(docId, rawStepInstructionIds, {
            kind: 'change',
            id: stepOut.changeId ?? `draft:${stepOut.anchorId ?? ''}:${model.docRevision}`,
            docRevision: model.docRevision,
            outcome: stepOut.changeId ? 'pending' : 'accepted',
          });
      if (linkOutcome.changed) anyTaskLinked = true;

      if (validated.tool === 'propose_edit') {
        this.appendLog(docId, {
          tool: 'propose_edit',
          status: 'applied',
          anchorId: stepOut.anchorId,
          summary: `Zaproponowano zmianę w ${stepOut.anchorId}`,
          reason: validated.command.reason,
          legalBasis: validated.command.legalBasis,
          needsVerification: validated.command.needsVerification,
          detectedCitations: validated.command.detectedCitations,
          verifications: validated.command.verifications,
        });
      } else if (validated.tool === 'propose_insert_paragraph') {
        this.appendLog(docId, {
          tool: 'propose_insert_paragraph',
          status: 'applied',
          anchorId: stepOut.anchorId,
          summary: `Wstawiono nową klauzulę (${stepOut.anchorId}) po ${stepOut.afterAnchorId ?? validated.command.afterAnchorId}`,
          reason: validated.command.reason,
          legalBasis: validated.command.legalBasis,
          needsVerification: validated.command.needsVerification,
          detectedCitations: validated.command.detectedCitations,
          verifications: validated.command.verifications,
        });
      } else {
        this.appendLog(docId, {
          tool: 'propose_comment',
          status: 'applied',
          anchorId: stepOut.anchorId,
          summary: validated.command.replyToCommentId
            ? `Dodano odpowiedź w wątku ${validated.command.replyToCommentId}`
            : `Dodano komentarz (${validated.command.category}) w ${stepOut.anchorId}`,
          legalBasis: validated.command.legalBasis,
          needsVerification: validated.command.needsVerification,
          detectedCitations: validated.command.detectedCitations,
          verifications: validated.command.verifications,
        });
      }
      const { afterAnchorId: _ignored, ...rest } = stepOut;
      linkedStepsOut.push({
        ...rest,
        ...(linkOutcome.linkedInstructionIds.length > 0 ? { linkedInstructionIds: linkOutcome.linkedInstructionIds } : {}),
        ...(linkOutcome.instructionWarnings.length > 0 ? { instructionWarnings: linkOutcome.instructionWarnings } : {}),
      });
    }
    if (anyTaskLinked) this.persistSession(session);

    const snapshot = await this.snapshotOf(session);
    const audit = this.auditFor(docId, model);
    this.audits.set(docId, audit);
    this.emitState(docId, model, snapshot, audit);

    return {
      status: 'applied',
      docRevision: batchRes.docRevision,
      steps: linkedStepsOut,
    };
  }

  /**
   * Diagnostic in-memory bisection after a foreign-invariant refusal at commit, solely to NAME the culprit step.
   * Never writes to disk and always rolls the session back to `lastGoodBytes`.
   */
  private async bisectBatchForeignViolation(
    docId: string,
    session: EngineSession,
    steps: readonly ValidatedBatchStep[],
  ): Promise<{ index: number; stepId: string; reason: string } | undefined> {
    const testSubset = async (subset: readonly ValidatedBatchStep[]): Promise<string | null> => {
      try {
        const res = await session.proposeBatch(subset);
        if (res.status === 'rejected') return res.reason;
        const bytes = await session.serialize();
        let draftEdit: OperationEdit | undefined;
        if (session.projection.mode === 'draft' && res.draftEdits && res.draftEdits.length > 0) {
          draftEdit = res.draftEdits.length === 1
            ? res.draftEdits[0]
            : { anchorId: '', start: 0, end: 0, delta: 0, batch: res.draftEdits };
        }
        return await this.foreignViolation(session.lastGoodBytes, bytes, [], false, false, this.ownAuthors(docId), draftEdit);
      } catch (error) {
        return error instanceof Error ? error.message : String(error);
      } finally {
        await session.rollback();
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
      await session.rollback();
    }
  }

  /**
   * D17: resolves a permanent paragraph id (`pid_<8 hex>`) once at the hub door into the paragraph's current
   * positional anchor (`p_NNN` or `tbl_N.r_R.c_C.p_P`) so every downstream guard, validator and log entry keeps
   * seeing positional anchors. Positional inputs pass through unchanged; malformed, vanished, merged, reissued
   * or story-part ids are refused before any mutation happens.
   */
  private async resolveProposalAnchorArgs(
    docId: string,
    session: EngineSession,
    toolName: 'propose_edit' | 'propose_insert_paragraph' | 'propose_comment',
    args: Record<string, unknown>,
  ): Promise<{ ok: true; args: Record<string, unknown> } | { ok: false; reason: string; rawAnchor: string }> {
    const field = toolName === 'propose_insert_paragraph' ? 'afterAnchorId' : 'anchorId';
    const raw = typeof args[field] === 'string' ? args[field] : '';
    const parsed = parseStableParaIdInput(raw);
    if (parsed.kind === 'positional') {
      return { ok: true, args };
    }
    if (parsed.kind === 'malformed') {
      return { ok: false, reason: malformedStableIdMessage(raw, parsed.missingPrefix), rawAnchor: raw };
    }
    const entries = extractParagraphEntries(session.projection.blocks);
    const ledger = this.paragraphIdLedgers.get(docId) ?? createInitialLedger(entries);
    const inBody = entries.some((entry) => entry.stableId === parsed.stableId);
    const storyMatch = inBody ? null : await findStoryAnchorByParaId(session.lastGoodBytes, parsed.stableId);
    const resolution = resolveStableId({
      stableId: parsed.stableId,
      entries,
      ledger,
      docRevision: session.projection.docRevision,
      tool: toolName,
      expectedDocRevisionMatches:
        typeof args.expectedDocRevision === 'number' &&
        args.expectedDocRevision === session.projection.docRevision,
      storyMatch,
    });
    if (!resolution.ok) {
      return { ok: false, reason: resolution.reason, rawAnchor: raw };
    }
    return { ok: true, args: { ...args, [field]: resolution.anchorId } };
  }

  // ---------------------------------------------------------------------------------------------------------------
  // R3: protocol of the editing window (GET working-copy, POST editor-save, editor:flush, doc:revision, A4).
  // ---------------------------------------------------------------------------------------------------------------

  private recordFileStamps(
    docId: string,
    originalPath: string,
    workingPath: string,
    precomputed?: { original: FileStamp | null; working: FileStamp | null },
  ): void {
    this.externalWatch.recordFileStamps(docId, originalPath, workingPath, precomputed);
  }

  /** R-WC3 review #2: refreshes only the working-copy stamp after writeVerifiedCopy so any concurrent X.docx edit stays detectable. */
  private recordWorkingStamp(docId: string, originalPath: string, workingPath: string): void {
    this.externalWatch.recordWorkingStamp(docId, originalPath, workingPath);
  }

  /** R-WC3 (G2): on-demand check used when a browser refreshes or reconnects (`GET /api/documents/active`). */
  checkExternalChange(docId: string, operation: ExternalChangeOperation = 'open'): ExternalChangeNotice | null {
    return this.externalWatch.checkExternalChange(docId, operation);
  }

  /** R-WC1 / R-WC3: inspects recorded disk stamps for original and working copy and returns structured notice with diskSha256 when either moved. */
  private detectExternalChange(
    docId: string,
    originalPath: string,
    workingPath: string,
    operation: ExternalChangeOperation = 'save',
  ): ExternalChangeNotice | null {
    return this.externalWatch.detectExternalChange(docId, originalPath, workingPath, operation);
  }

  /** A4 / R-WC1: refuses a write, export or reset when the original or the working copy changed on disk since the hub last read or wrote it. */
  private assertNoExternalChange(
    docId: string,
    originalPath: string,
    workingPath: string,
    operation: ExternalChangeOperation = 'save',
  ): void {
    this.externalWatch.assertNoExternalChange(docId, originalPath, workingPath, operation);
  }

  /**
   * R-WC4 / G1 / G5: allows frictionless re-export of a file written by this hub session when nobody changed it;
   * refuses with ExportOutputExistsError (`code: 'output_exists'`) when the target already exists and was changed
   * externally or existed before this hub exported it, unless `overwrite: true` is passed.
   */
  private assertDerivedOutputOverwrite(outputPath: string, exists: boolean, overwrite: boolean): void {
    if (!exists || overwrite) return;
    const outputFileName = path.basename(outputPath);
    const recorded = this.exportStamps.get(outputPath);
    if (recorded) {
      const change = externalChange(outputPath, recorded);
      if (change === null) return;
      throw new ExportOutputExistsError(
        outputFileName,
        `Plik „${outputFileName}” już istnieje w katalogu roboczym i zmienił się na dysku poza TropWord od ostatniego eksportu (sprawdzono rozmiar, czas modyfikacji i sumę sha256 pliku); nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowy plik.`,
      );
    }
    throw new ExportOutputExistsError(
      outputFileName,
      `Plik „${outputFileName}” już istnieje w katalogu roboczym i nie został utworzony w bieżącej sesji Huba (sprawdzono obecność pliku na dysku przez lstat); nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowy plik.`,
    );
  }

  /** The server installs the gate that sends `editor:flush` to the windows of a document and waits for them. */
  setEditorFlushGate(gate: EditorFlushGate | null): void {
    this.editorFlushGate = gate;
  }

  /**
   * Before an agent's operation the windows of the document save their pending edits (the save goes through the
   * queue ahead of the operation, so the operation is validated on the lawyer's text: PROP-04). A window that still
   * holds edits in the fragment the operation targets makes it a refusal (owner decision 6).
   */
  private async flushEditorBeforeAgent(toolName: string, args: Record<string, unknown>, flush: EditorFlushGuard = {}): Promise<ApplyResult | null> {
    const targets = agentTargetAnchors(toolName, args);
    if (!targets || !this.editorFlushGate) return null;
    const docId = String(args.docId || this.activeDocId || '');
    const session = this.sessions.get(docId);
    if (!session) return null;
    const started = Date.now();
    const ack = await this.editorFlushGate(docId, session.projection.docRevision);
    if (!ack) return null;
    flush.flushId = ack.flushId;
    this.lastFlush.set(docId, { ...ack, waitedMs: ack.waitedMs ?? Date.now() - started });
    if (ack.unknown) {
      // R3c item 4: the window cannot name the paragraphs it holds unsaved edits in; no agent operation may land.
      this.appendLog(docId, { tool: toolName, status: 'rejected', summary: `Odrzucono ${toolName}: okno ma niezapisane poprawki w nieustalonych akapitach.`, reason: UNKNOWN_EDITING_MESSAGE });
      if (toolName === 'propose_batch') {
        const rawSteps = Array.isArray(args.steps) ? args.steps : [];
        const steps: BatchStepResult[] = rawSteps.map((raw, index) => {
          const obj = raw && typeof raw === 'object' ? (raw as Record<string, unknown>) : {};
          const stepArgs = obj.args && typeof obj.args === 'object' ? (obj.args as Record<string, unknown>) : {};
          const tool = typeof obj.tool === 'string' ? obj.tool : '';
          const anchorId = tool === 'propose_insert_paragraph'
            ? (typeof stepArgs.afterAnchorId === 'string' ? stepArgs.afterAnchorId : undefined)
            : (typeof stepArgs.anchorId === 'string' ? stepArgs.anchorId : undefined);
          return {
            stepId: typeof obj.stepId === 'string' ? obj.stepId : `#${index + 1}`,
            index,
            tool,
            status: 'not_applied',
            ...(anchorId ? { anchorId } : {}),
          };
        });
        return { status: 'rejected', docRevision: session.projection.docRevision, reason: UNKNOWN_EDITING_MESSAGE, steps } as unknown as ApplyResult;
      }
      return { status: 'rejected', reason: UNKNOWN_EDITING_MESSAGE };
    }
    // R3p B3a: which paragraphs the operation touches is known only when it is applied (after the operations queued
    // before it), so the caret and unsaved-paragraph check waits for the document queue (editingRefusal).
    if ((ack.caretParaIds ?? []).length === 0 && ack.pendingParaIds.length === 0) return null;
    flush.ack = ack;
    return null;
  }

  /**
   * Break-it 1.4 / 1.5: before an operation that writes the document out (save_working_copy, an export), every window of the
   * document is asked to save its pending typing (the same `editor:flush` an agent's proposal sends), so the file holds what the
   * lawyer typed in ANY window and not only in the one that asked. It runs before the document's queue is entered (the windows
   * save through that queue). The windows hold the lawyer's typing until `editor:release`, sent when the operation ended.
   * Nothing is refused here: the caret and unsaved-paragraph refusals belong to the proposals that edit a paragraph.
   */
  private async withWindowsFlushed<T>(docId: string, run: () => Promise<T>): Promise<T> {
    const session = docId ? this.sessions.get(docId) : undefined;
    let flushId: string | undefined;
    let held = false;
    if (session && this.editorFlushGate) {
      const started = Date.now();
      const ack = await this.editorFlushGate(docId, session.projection.docRevision);
      if (ack) {
        held = true;
        flushId = ack.flushId;
        this.lastFlush.set(docId, { ...ack, waitedMs: ack.waitedMs ?? Date.now() - started });
      }
    }
    try {
      return await run();
    } finally {
      if (held) this.emit({ type: 'editor:release', docId, payload: flushId ? { flushId } : {} });
    }
  }

  /**
   * R3p B3a: the refusals an agent operation gets because the lawyer's window is in the paragraphs it touches: the
   * caret paragraph (R3n D3b) and the paragraphs with unsaved edits. Runs inside the document queue, right before the
   * operation is applied, so the paragraphs are those the arguments resolve to in the current bytes (the operations
   * queued before it may have shifted the positional anchors). The paraIds come from the window's acknowledgement.
   */
  private async editingRefusal(docId: string, toolName: string, args: Record<string, unknown>, ack: EditorFlushAck): Promise<ApplyResult | null> {
    const caret = ack.caretParaIds ?? [];
    // The paraIds name paragraphs of the bytes the window holds; the working copy's bytes are the current ones.
    const current = this.sessions.get(docId);
    if (!current) return null;
    const bytes = await withParaIds(current.lastGoodBytes);
    // R3o B3: the paragraphs the operation really modifies or anchors to (a cell alias, a reply's parent thread, the
    // paragraph after a table for an insert), not only the anchor its arguments name.
    const real = (await agentTargetParagraphs(bytes, toolName, args, current.projection.comments)) ?? agentTargetAnchors(toolName, args) ?? [];
    // R3n D3b: never in the paragraph that holds the lawyer's caret (the rest of the document stays open).
    const atCaret = caret.length ? anchorsOverlap(await anchorsForParaIds(bytes, caret), real) : [];
    if (atCaret.length) {
      const reason = caretParagraphMessage(atCaret);
      this.appendLog(docId, { tool: toolName, status: 'rejected', anchorId: atCaret[0], summary: `Odrzucono ${toolName}: prawnik ma kursor w tym akapicie.`, reason });
      return { status: 'rejected', reason };
    }
    if (ack.pendingParaIds.length === 0) return null;
    const pending = await anchorsForParaIds(bytes, ack.pendingParaIds);
    const hit = anchorsOverlap(pending, real);
    if (hit.length === 0) return null;
    const reason = editingFragmentMessage(hit);
    this.appendLog(docId, { tool: toolName, status: 'rejected', anchorId: hit[0], summary: `Odrzucono ${toolName}: prawnik edytuje ten fragment w oknie.`, reason });
    return { status: 'rejected', reason };
  }

  /**
   * The bytes the window loads, with the revision they belong to. Every paragraph carries a w14:paraId (assigned the
   * same way for the same bytes), so the window's paraIds name the hub's paragraphs for both engines.
   */
  async getWorkingCopy(docId: string): Promise<{ bytes: Uint8Array; docRevision: number; fileName: string; savedFrom?: string }> {
    // R3b item 3: read through the document's FIFO queue, so bytes and revision come from the same finished state
    // (never the previous bytes with the revision of an operation still being written and verified).
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono otwartego dokumentu o ID ${docId}`);
      // R3k / R6 B3: a copy of the document's bytes with paraIds and missing Heading1/2/3 style definitions so the
      // window can apply headings even on templates without heading styles (never mutates session memory).
      const bytes = await withHeadingStyles(await withParaIds(session.lastGoodBytes));
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      // R3l: when a window save made this revision, the hash of the bytes the window sent (the hub stores them
      // normalized, e.g. with paraIds), so the window can recognize its own late save.
      const from = this.savedFrom.get(docId);
      const savedFrom = from && from.revision === session.projection.docRevision ? from.sha256 : undefined;
      return { bytes: copy, docRevision: session.projection.docRevision, fileName: session.projection.fileName, savedFrom };
    });
  }

  /** anchor → paraId in the bytes the window loads (same ids as getWorkingCopy). */
  async paraIdMap(docId: string): Promise<{ docRevision: number; paraIds: Record<string, string> }> {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono otwartego dokumentu o ID ${docId}`);
      return { docRevision: session.projection.docRevision, paraIds: await paraIdsByAnchor(await withParaIds(session.lastGoodBytes)) };
    });
  }

  /**
   * The window saves the lawyer's edits. Same FIFO queue and guards as an agent's operation; a stale baseRevision
   * is `stale` (HTTP 409) and the hub keeps nothing from the bytes. A refusal leaves the working copy unchanged.
   */
  async editorSave(docId: string, baseRevision: number, windowBytes: Uint8Array): Promise<
    | { status: 'applied' | 'unchanged'; docRevision: number }
    | { status: 'stale' | 'rejected'; docRevision: number; reason: string }
  > {
    return this.enqueueForDoc(docId, async () => {
      const session = this.sessions.get(docId);
      if (!session) throw new Error(`Nie znaleziono otwartego dokumentu o ID ${docId}`);
      const model = session.projection;
      if (!Number.isInteger(baseRevision) || baseRevision !== model.docRevision) {
        return { status: 'stale' as const, docRevision: model.docRevision, reason: staleRevisionMessage(baseRevision, model.docRevision) };
      }
      const before = session.lastGoodBytes;
      const beforeWithIds = await withParaIds(before);
      if (
        Buffer.compare(Buffer.from(before), Buffer.from(windowBytes)) === 0 ||
        Buffer.compare(Buffer.from(beforeWithIds), Buffer.from(windowBytes)) === 0 ||
        Buffer.compare(Buffer.from(await withHeadingStyles(beforeWithIds)), Buffer.from(windowBytes)) === 0
      ) {
        return { status: 'unchanged' as const, docRevision: model.docRevision };
      }
      // Enter in the window: text typed into the NEW paragraph carries no run properties (a Times New Roman 12 table cell
      // came out in the style font). The new paragraph's property-less text runs get the split neighbour's run properties
      // (src/core/inherit-run-format.ts); every guard below sees these bytes. The window's own bytes stay the savedFrom hash.
      const bytes = await inheritNewRunFormatting(beforeWithIds, windowBytes, this.defaultAuthor);
      const refuse = (reason: string) => {
        this.appendLog(docId, { tool: 'editor_save', status: 'rejected', summary: 'Nie zapisano poprawek z okna.', reason });
        return { status: 'rejected' as const, docRevision: model.docRevision, reason };
      };
      try {
        await assertWellFormedDocxXml(Buffer.from(bytes), Buffer.from(before));
      } catch (error) {
        return refuse(`${EDITOR_SAVE_PREFIX} Pakiet z okna nie jest poprawnym plikiem .docx: ${error instanceof Error ? error.message : String(error)}`);
      }
      const removedParts = await removedPackageParts(before, bytes);
      if (removedParts.length) return refuse(removedPartsMessage(removedParts));
      // R4j C: the window does not change the identity (w14:paraId) of an existing comment.
      const idRefusal = await commentIdentityRefusal(before, bytes);
      if (idRefusal) return refuse(idRefusal);

      let next: EngineSession;
      try {
        next = await this.openSession(bytes, {
          docId, fileName: model.fileName, originalPath: model.originalPath, workingPath: model.workingPath,
          sessionPath: model.sessionPath, originalSha256: model.originalSha256, mode: model.mode,
          docRevision: model.docRevision, lastCheckpointAt: model.lastCheckpointAt,
        });
      } catch (error) {
        return refuse(`${EDITOR_SAVE_PREFIX} Silnik nie otworzył pakietu z okna: ${error instanceof Error ? error.message : String(error)}`);
      }
      next.restorePersisted({ docRevision: model.docRevision + 1, mode: model.mode, metadata: session.exportMetadata() });
      // R3b: identity of every pending change first (decided, moved, or typed over), then the remaining checks.
      const [beforeChanges, afterChanges] = await Promise.all([changeIdentities(before), changeIdentities(bytes)]);
      // QA R4: an own-side change the lawyer accepted (kept tracked) may be refined in the window like the lawyer's own.
      const approvedNow = this.approvedChanges.get(docId);
      // The XML w:id of every element of an accepted change (the card id is not the w:id; revisionIds are).
      const approvedWids = new Set<string>();
      if (approvedNow && approvedNow.size > 0) {
        for (const change of (await session.snapshot(this.defaultAuthor, { exportBlockers: false })).trackedChanges) {
          if (!approvedNow.has(change.changeId)) continue;
          for (const id of change.revisionIds ?? []) approvedWids.add(String(id));
          const wid = /:w:(?:ins|del):(\d+)$/.exec(change.changeId)?.[1];
          if (wid) approvedWids.add(wid);
        }
      }
      const ownSide = this.ownAuthors(docId);
      const { refusal: identity, splits, addedForeign, retainedInsertedMarkIds, editableParts } = analyzeIdentity(
        beforeChanges, afterChanges, this.defaultAuthor, model.mode === 'review',
        (change) => ownSide.has(change.author) && change.id !== undefined && approvedWids.has(change.id),
      );
      if (identity) return refuse(identity);
      // R3k D2 / R3l: every part of a change split by the lawyer's typing keeps that change's reason and verification
      // flag ("do sprawdzenia"); the parts are found by position (analyzeIdentity), mapped to changeIds by w:id.
      // P3000: the raw snapshots (changes and comments only, no export-blocker scan) are read at most once each:
      // the one before the save, and the one after it until the split metadata below changes it.
      let beforeSnapshot: Promise<DocumentSnapshot> | undefined;
      let afterSnapshot: Promise<DocumentSnapshot> | undefined;
      const snapshotBefore = () => (beforeSnapshot ??= session.snapshot(this.defaultAuthor, { exportBlockers: false }));
      const snapshotAfter = () => (afterSnapshot ??= next.snapshot(this.defaultAuthor, { exportBlockers: false }));
      if (splits.length) {
        const carried = carrySplitMetadata(
          splits,
          (await snapshotBefore()).trackedChanges,
          (await snapshotAfter()).trackedChanges,
          session.exportMetadata().changeReasons,
        );
        if (carried === null) return refuse(ambiguousSplitMessage(splits.length, [...new Set(splits.map((split) => split.author))].sort().join(', ')));
        const metadata = session.exportMetadata();
        next.restorePersisted({
          docRevision: model.docRevision + 1, mode: model.mode,
          metadata: { ...metadata, changeReasons: { ...metadata.changeReasons, ...carried } },
        });
        afterSnapshot = undefined; // the carried metadata changes what the snapshot after the save reads
      }
      // R3c: review mode compares the text before changes in R paragraphs (a tracked Enter is not a paragraph break).
      const untracked = model.mode === 'review' ? firstUntrackedDifference(beforeChanges, afterChanges) : null;
      if (untracked !== null) {
        const [anchor] = await anchorsForParaIds(beforeWithIds, [untracked]);
        return refuse(untrackedEditMessage(anchor ?? untracked));
      }
      const refusal = describeEditorSaveRefusal(
        { model, snapshot: await snapshotBefore() },
        { model: next.projection, snapshot: await snapshotAfter() },
        this.defaultAuthor,
        splits.map((split) => ({ author: split.author, texts: split.partTexts })),
        addedForeign,
      );
      if (refusal) return refuse(refusal);
      // R3o B5: the assistant counts as an own author in the XML comparison below, so its comments (and the metadata,
      // anchors and threads of every other author's) are protected here by identity.
      // P3000: withParaIds depends on its input only (R3g), so the copy made above is the same bytes.
      const commentRefusal = await protectedCommentsRefusal(beforeWithIds, bytes, this.defaultAuthor);
      if (commentRefusal) return refuse(commentRefusal);
      const [left, right] = await Promise.all([readForeignPackageParts(before), readForeignPackageParts(bytes)]);
      const own = this.ownAuthors(docId);
      const violation = describeForeignInvariantViolation(collectForeignElements(left, own), collectForeignElements(right, own), [], {
        dropComments: false, allowAddedCopies: false, canonical: true,
      });
      if (violation) return refuse(`${EDITOR_SAVE_PREFIX} ${violation}`);

      if (next instanceof FolioEngineSession && session instanceof FolioEngineSession) {
        next.refreshInsertedMarkMetadata(session, retainedInsertedMarkIds);
      }
      this.sessions.set(docId, next);
      try {
        await this.writeVerifiedCopy(docId, next, []);
      } catch (error) {
        this.sessions.set(docId, session);
        return refuse(error instanceof Error ? error.message : String(error));
      }
      if (!this.authorConfigured) this.placeholderEditedDocs.add(docId);
      this.savedFrom.set(docId, { revision: next.projection.docRevision, sha256: crypto.createHash('sha256').update(windowBytes).digest('hex') });
      this.appendLog(docId, {
        tool: 'editor_save',
        status: 'applied',
        summary: `Zapisano poprawki prawnika z okna (rev.${next.projection.docRevision}).`,
      });
      // QA R4: the parts of a refined accepted change stay accepted (bound to their new content).
      // folio renumbers the parts, so they are found by place: in a paragraph that held an accepted change, an own-side
      // change of the assistant that is new after this save (or the accepted one itself) is what is left of it; the parts of
      // a split change that was not accepted (splits) never count.
      if (editableParts.length > 0 && approvedNow && approvedNow.size > 0) {
        const beforeRaw = await snapshotBefore();
        const afterRaw = await next.snapshot(this.defaultAuthor, { exportBlockers: false });
        const beforeIds = new Set(beforeRaw.trackedChanges.map((change) => change.changeId));
        const approvedAnchors = new Set(beforeRaw.trackedChanges.filter((change) => approvedNow.has(change.changeId)).map((change) => change.anchorId));
        const notAccepted = new Set(splits.flatMap((split) => split.partIds).filter((id): id is string => id !== undefined));
        for (const change of afterRaw.trackedChanges) {
          const wid = /(\d+)$/.exec(change.changeId)?.[1];
          if (change.author === this.defaultAuthor || !ownSide.has(change.author) || !approvedAnchors.has(change.anchorId)) continue;
          if (wid !== undefined && notAccepted.has(wid)) continue;
          if (beforeIds.has(change.changeId) && !approvedNow.has(change.changeId)) continue;
          approvedNow.set(change.changeId, LexDocxHubService.approvalFingerprint(change));
        }
        this.persistSession(next);
      }
      const snapshot = await this.snapshotOf(next);
      const audit = this.auditFor(docId, next.projection);
      this.audits.set(docId, audit);
      this.emitState(docId, next.projection, snapshot, audit);
      return { status: 'applied' as const, docRevision: next.projection.docRevision };
    });
  }
}
