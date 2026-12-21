import type { DocumentSnapshot, LawyerDecisionRecord, LawyerInstruction, PdfMissingFont, SessionLogEntry, WorkMode, ZipLeakAudit } from '../core/types';
import type { SessionMetadata } from '../core/engine-session';
import type { EditorFlushAck } from './editor-sync';
import type { ChangeContentFingerprint } from './sidecar-repair';
import type { ParagraphIdLedger, RemovedParagraphIdEntry } from '../core/stable-para-ids';

export type { ParagraphIdLedger, RemovedParagraphIdEntry };

export interface PreparedExport {
  targetAuthor: string;
  buffer: Uint8Array;
  exportDateMinute: string;
  authorRemappedCount: number;
  revisionDateUpdatedCount: number;
  rsidStrippedCount: number;
  assistantLeakCount: number;
  leakAudit: ZipLeakAudit;
  folioMarkupRemovedCount: number;
  assistantCommentsExcluded?: number;
  assistantCommentsIncluded?: number;
  otherCommentsExcluded?: number;
  hiddenText?: { action: 'remove' | 'keep'; places: number; remaining: number };
  /** Clean: the changes with an open verification flag that this export accepts (the lawyer confirmed them). */
  flaggedChanges: Array<{ changeId: string; author: string }>;
  /** Clean: the changes without a flag that this export accepts (R4g D8). */
  ordinaryChanges: Array<{ changeId: string; author: string }>;
  /** Redline: how many changes with an open verification flag the file carries (the real export asks for a confirmation; a prepared trial is never reused for it). */
  openFlagCount?: number;
}

export interface ExportInfo {
  redline: string[];
  /** Redline with the assistant's comments left in; only when there are such comments. */
  redlineWithComments?: string[];
  clean: string[];
  assistantComments: number;
  /** R4g B4: the hidden text of the package; its sentence is in the three lists above. */
  hiddenText?: NonNullable<DocumentSnapshot['hiddenText']>;
  /** R-PDF-F (additive): fonts used in the document that are not among the bundled @stll/folio-fonts families. */
  missingFonts?: PdfMissingFont[];
}

export interface PersistedSessionSidecar {
  docId: string;
  fileName: string;
  originalSha256: string;
  /** R-WC2 (additive): SHA-256 of X.asystent.docx as last written by the hub. Absent in older sidecars. */
  workingSha256?: string;
  docRevision: number;
  mode: WorkMode;
  savedAt: string;
  changeReasons: SessionMetadata['changeReasons'];
  /** R-WC2 (additive): content descriptors for changes in changeReasons, for safe re-pairing after external w:id renumbering. */
  changeFingerprints?: Record<string, ChangeContentFingerprint>;
  commentMeta: SessionMetadata['commentMeta'];
  /** Lawyer decision journal (Trop dziennik.jsonl equivalent) */
  decisions: LawyerDecisionRecord[];
  log: SessionLogEntry[];
  /** R4g B5 (additive): comments of the lawyer marked internal; the marker lives here, never in the docx. */
  internalComments?: InternalCommentMark[];
  /** R4h A (additive): the identities of the comments (see CommentIdentity). */
  commentIdentities?: CommentIdentity[];
  /** R-WC5 (G4, additive): author aliases explicitly confirmed by the lawyer as their own for this document. Absent when empty. */
  confirmedAuthorAliases?: string[];
  /** QA R4 P0 (additive): changes of the lawyer's own side approved in the window and kept tracked for `.klient.docx`. */
  approvedChangeIds?: string[];
  /** QA R4 (additive): the content fingerprint each approval is bound to (see approvedChangeIds). */
  approvedFingerprints?: Record<string, string>;
  /** D17 (additive): permanent paragraph stableId ledger (epoch, issued, removed/merged) for this session. Absent in older sidecars. */
  paragraphIds?: ParagraphIdLedger;
  /** Zadania dla Asystenta (1B, additive): lawyer's private task queue. Persisted ONLY here, never in any .docx/.pdf. Absent when empty. */
  lawyerInstructions?: LawyerInstruction[];
  /** Zadania dla Asystenta (1B, additive): monotonic task numbering counter (#1, #2...). Absent when empty. */
  lawyerInstructionSeq?: number;
}

/**
 * A comment of the lawyer kept out of the exports, by the identity the hub gave it (R4h A): `commentId` is a stable id of the
 * hub (`cm_…`), not the number of the comment in the package, which the window renumbers and which can be used again.
 */
export interface InternalCommentMark {
  commentId: string;
}

/**
 * R4h A: what the hub knows about one comment besides its package number. The identity follows the comment through saves, the
 * renumbering by the window and a restart: first by its durable id (when the package has one), then by number, author and text,
 * then by author and text alone. A comment that none of these finds again is lost, never guessed.
 */
export interface CommentIdentity {
  id: string;
  wid: string;
  author: string;
  textHash: string;
  durableId?: string;
  /** The first 60 characters of the text, to name the comment to the lawyer. */
  preview?: string;
  /** The usable w14:paraIds of the comment (unique in the package, below 0x80000000); a thread is linked by them, not by w:id. */
  paraIds?: string[];
}

export interface HubEvent {
  type: 'doc:state' | 'doc:instructions' | 'tasks:listeners' | 'audit:report' | 'session:log' | 'clients:count' | 'doc:revision' | 'editor:flush' | 'editor:release' | 'doc:external_change' | 'doc:opened';
  docId?: string;
  /** PR4: per-document monotonic sequence number of a `doc:state` event (envelope only, never in the payload). */
  stateSeq?: number;
  /** PR4: identity of the hub process that stamped `stateSeq`; a new epoch means the hub restarted. */
  hubEpoch?: string;
  payload: unknown;
}

/** R3p B3a: what an agent operation carries from the window's flush to the document queue (see editingRefusal). */
export interface EditorFlushGuard {
  flushId?: string;
  ack?: EditorFlushAck;
}
