import { humanLocationLabel, useAnchorLabeler } from './para-label';
import { useEffect, useMemo, useRef, useState } from 'react';
import { formatLocalDateTime } from './format-local-date';
import { useModalFocus } from './useModalFocus';
import {
  AlertTriangle,
  Check,
  CheckCheck,
  CheckCircle2,
  ChevronDown,
  Download,
  Lock,
  ShieldCheck,
  X,
} from 'lucide-react';
import { assistantExportNameMessage, isAssistantName } from '../core/author-name';
import { buildInitialVerifications, isVerificationOpen } from '../core/legal-audit';
import { validateLawyerAuthorName } from '../core/anchor-validator';
import { polishCount } from '../core/polish';
import { exportOptionsWithConfirmation, flagConfirmationStillHolds, flaggedChangeIds, flaggedFingerprints, threadSelection, type FlagConfirmation } from '../core/export-gate';
import { isChangeActionAvailable, isCleanExportBlockedByChange, type AuthorAliasWarning, type CitationKind, type CommentThread, type ExportMode, type ExportOptions, type ExportPdfOptions, type ExportPdfResult, type ExportResult, type PdfMissingFont, type PdfWarningConfirmation, type TrackedChangeSummary } from '../core/types';

const citationTypeLabels: Record<CitationKind, string> = {
  act: 'przepisy prawa',
  ruling: 'orzeczenia',
  eu: 'prawo UE',
  interpretation: 'interpretacje',
};

/** R4g D9: a thread that starts with a comment of the assistant: the comment, and the replies that belong to it. */
function assistantThreadsOf(comments: readonly CommentThread[]): Array<{ id: string; fingerprint: string; preview: string; comments: number; repliesByOthers: number }> {
  const preview = (text: string) => (text.length > 70 ? `${text.slice(0, 70)}…` : text);
  return [
    ...comments.filter((thread) => thread.author === 'Asystent').map((thread) => ({
      id: thread.stableId ?? thread.id,
      fingerprint: thread.fingerprint ?? '',
      preview: `„${preview(thread.body)}”`,
      comments: 1 + thread.replies.length,
      repliesByOthers: thread.replies.filter((reply) => reply.author !== 'Asystent').length,
    })),
    // A reply of the assistant in a thread of another author is a thread of its own for the export.
    ...comments.filter((thread) => thread.author !== 'Asystent').flatMap((thread) => thread.replies.filter((reply) => reply.author === 'Asystent').map((reply) => ({
      id: reply.stableId ?? reply.id, fingerprint: reply.fingerprint ?? '', preview: `„${preview(reply.body)}” (odpowiedź w wątku: ${thread.author})`, comments: 1, repliesByOthers: 0,
    }))),
  ];
}

function describeOpenCitationTypes(changes: TrackedChangeSummary[], comments: readonly CommentThread[]): string {
  const sources = [...changes, ...comments.flatMap((thread) =>
    thread.resolved ? thread.replies : [thread, ...thread.replies])];
  const counts = new Map<CitationKind, number>();
  for (const source of sources) {
    const open = source.verifications?.length
      ? source.verifications.filter(isVerificationOpen)
      : source.needsVerification
        ? buildInitialVerifications(source.detectedCitations ?? [])
        : [];
    for (const { citation } of open) {
      counts.set(citation.kind, (counts.get(citation.kind) ?? 0) + 1);
    }
  }
  return Array.from(counts, ([kind, count]) => `${citationTypeLabels[kind]} (${count})`).join(', ');
}

interface ExportClientModalProps {
  fileName: string;
  defaultAuthor: string;
  /** QA R2 P1-6 (variant A): false when no --author / LEX_AUTHOR / saved author is configured yet. */
  authorConfigured?: boolean;
  openVerificationFlags: number;
  trackedChanges: TrackedChangeSummary[];
  comments?: readonly CommentThread[];
  clientExportBlockers?: readonly string[];
  cleanExportBlockers?: readonly string[];
  /** Blockers of the redline export when the assistant comments stay in (only when there are such comments). */
  clientExportBlockersWithComments?: readonly string[];
  /** R4g B4: the hidden text of the document, when there is any; the lawyer decides on this screen. */
  hiddenText?: { places: number; locations: string[]; message: string; fingerprint: string; previews?: string[] };
  /** R-WC5 (G4): unconfirmed default editor aliases or variants of the lawyer's name. */
  authorAliasWarnings?: readonly AuthorAliasWarning[];
  /** R-WC5 (G4): aliases explicitly confirmed by the lawyer as their own for this document. */
  confirmedAuthorAliases?: readonly string[];
  /** R-PDF-F: fonts actually used in the document that are outside the bundled @stll/folio-fonts families. */
  missingFonts?: readonly PdfMissingFont[];
  /** KOM-05: the comments written by the assistant, which the redline export leaves out unless the lawyer includes them. */
  assistantCommentCount?: number;
  /** EKS-08: false until the lists of blockers are known for the current revision; both buttons stay off meanwhile. */
  exportListsReady?: boolean;
  /** A30: the revision of the document now; a file generated for another revision is not offered for download. */
  docRevision?: number;
  /** Zadania dla Asystenta: count of open tasks (shown as a calm 1-line privacy reassurance). */
  openLawyerTasksCount?: number;
  onClose: () => void;
  onExport: (mode: ExportMode, lawyerAuthor: string, options?: ExportOptions) => Promise<ExportResult>;
  onExportPdf?: (lawyerAuthor: string, options?: ExportPdfOptions) => Promise<ExportPdfResult>;
  onConfirmAuthorAlias?: (alias: string, treatAsOwn: boolean) => Promise<void>;
  onAcceptChange: (changeId: string) => Promise<void>;
  onRejectChange: (changeId: string) => Promise<void>;
  onAcceptAllByAuthor: (author: string) => Promise<void>;
  onRejectAllByAuthor: (author: string) => Promise<void>;
  initialMode?: ExportMode;
  /** Test seam: the threads ticked at the start, with the fingerprint the lawyer saw when ticking. */
  initialSelection?: Record<string, string>;
  /** Test seam, like initialMode: renders the panel shown after a finished export. */
  initialResult?: ExportResult | null;
  /** Test seams: the revision `initialResult` was made for, the choice of the comments, the flags that were confirmed. */
  initialResultRevision?: number;
  initialIncludeAssistantComments?: boolean;
  initialFlagConfirmation?: FlagConfirmation | null;
  /** R6c test seams for PDF result state. */
  initialPdfResult?: ExportPdfResult | null;
  initialPdfResultRevision?: number;
  /** R-UX2 test seams for .klient.docx / .final.docx output_exists overwrite state. */
  initialDocxExists?: { mode: ExportMode; reason: string; outputFileName?: string } | null;
  initialDocxExistsRevision?: number;
}

/**
 * After the PDF is saved the confirmation step is over: keep the factual warning, drop the stale
 * "Potwierdź zapis mimo to, aby utworzyć plik PDF." call to action that belongs to the pre-save warning.
 */
export function stripStalePdfConfirmationPrompt(message: string): string {
  return message.replace(/\s*Potwierdź zapis mimo to, aby utworzyć plik PDF\.?/g, '').trim();
}

export function ExportClientModal({
  fileName,
  defaultAuthor,
  authorConfigured,
  openVerificationFlags,
  trackedChanges,
  comments = [],
  clientExportBlockers,
  cleanExportBlockers,
  clientExportBlockersWithComments,
  hiddenText,
  authorAliasWarnings,
  confirmedAuthorAliases,
  missingFonts,
  assistantCommentCount,
  exportListsReady = true,
  docRevision,
  onClose,
  onExport,
  onExportPdf,
  onConfirmAuthorAlias,
  onAcceptChange,
  onRejectChange,
  onAcceptAllByAuthor,
  onRejectAllByAuthor,
  initialMode = 'redline',
  initialSelection,
  initialResult = null,
  initialResultRevision,
  initialIncludeAssistantComments = false,
  initialFlagConfirmation = null,
  initialPdfResult = null,
  initialPdfResultRevision,
  initialDocxExists = null,
  initialDocxExistsRevision,
  openLawyerTasksCount = 0,
}: ExportClientModalProps) {
  const anchorLabel = useAnchorLabeler();
  const openAssistantProposals = trackedChanges.filter((change) => change.author === 'Asystent' && !change.approved && !/^part:/.test(change.changeId)).length;
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef);
  const [mode, setMode] = useState<ExportMode>(initialMode);
  const effectiveAuthorConfigured = authorConfigured ?? defaultAuthor.trim().length > 0;
  const [lawyerAuthor, setLawyerAuthor] = useState(effectiveAuthorConfigured ? defaultAuthor : '');
  const ownAuthors = useMemo(
    () => new Set(['Asystent', defaultAuthor || 'Prawnik', ...(confirmedAuthorAliases ?? [])]),
    [defaultAuthor, confirmedAuthorAliases],
  );
  // EKS-12 / DEC-04: the confirmation remembers which flagged changes and which revision it was given for; any other
  // change of the document makes it void.
  const flaggedNow = useMemo<FlagConfirmation>(
    () => ({
      changeIds: flaggedChangeIds(trackedChanges, ownAuthors),
      docRevision: docRevision ?? 0,
      // R4c: the confirmation is for the content of the changes shown here, not only for their numbers.
      fingerprints: flaggedFingerprints(trackedChanges, ownAuthors),
    }),
    [trackedChanges, ownAuthors, docRevision],
  );
  const [confirmation, setConfirmation] = useState<FlagConfirmation | null>(initialFlagConfirmation);
  const confirmedFlags = flagConfirmationStillHolds(confirmation, flaggedNow);
  const [includeAssistantComments, setIncludeAssistantComments] = useState(initialIncludeAssistantComments);
  // R4g D6/D9: the threads of the assistant (the comment and all its replies) go or stay as a whole; none goes by default.
  const assistantThreads = useMemo(() => assistantThreadsOf(comments), [comments]);
  // R4j E: a tick keeps the fingerprint of the thread as it was when ticked; a thread that changed since is unticked (see threadSelection).
  const [seenThreads, setSeenThreads] = useState<Record<string, string>>(initialSelection ?? {});
  // R4g B4: the decision is bound to the fingerprint of the hidden text the lawyer saw; other hidden text voids it.
  const [hiddenChoice, setHiddenChoice] = useState<{ action: 'remove' | 'keep'; fingerprint: string } | null>(null);
  const hiddenDecision = hiddenText && hiddenChoice?.fingerprint === hiddenText.fingerprint ? hiddenChoice : null;
  const selection = useMemo(() => threadSelection(seenThreads, assistantThreads), [seenThreads, assistantThreads]);
  const chosenThreads = selection.chosen;
  const [threadsExpanded, setThreadsExpanded] = useState<boolean>(
    () => initialIncludeAssistantComments || chosenThreads.length > 0 || selection.changed.length > 0,
  );
  useEffect(() => {
    if (includeAssistantComments || chosenThreads.length > 0 || selection.changed.length > 0) {
      setThreadsExpanded(true);
    }
  }, [includeAssistantComments, chosenThreads.length, selection.changed.length]);
  const includedThreadCount = includeAssistantComments ? assistantThreads.length : chosenThreads.length;
  const [resultRevision, setResultRevision] = useState<number | undefined>(initialResultRevision);
  const [isExporting, setIsExporting] = useState(false);
  const [isExportingPdf, setIsExportingPdf] = useState(false);
  const [busyDecisionId, setBusyDecisionId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [lastResult, setResult] = useState<ExportResult | null>(initialResult);
  const [docxExists, setDocxExists] = useState<{ mode: ExportMode; reason: string; outputFileName?: string } | null>(initialDocxExists);
  const [docxExistsRevision, setDocxExistsRevision] = useState<number | undefined>(initialDocxExistsRevision);
  const [docxExistsKey, setDocxExistsKey] = useState<string | undefined>(undefined);
  const [docxOverwrite, setDocxOverwrite] = useState(false);
  const [lastPdfResult, setPdfResult] = useState<ExportPdfResult | null>(initialPdfResult);
  const [pdfResultRevision, setPdfResultRevision] = useState<number | undefined>(initialPdfResultRevision);
  const [pdfResultKey, setPdfResultKey] = useState<string | undefined>(undefined);
  const [pdfOverwrite, setPdfOverwrite] = useState(false);
  // A30: "ready to download" is about the current file, so a result made for another revision is not offered.
  const resultIsCurrent = docRevision === undefined || resultRevision === undefined || resultRevision === docRevision;
  const docxExistsIsCurrent = docRevision === undefined || docxExistsRevision === undefined || docxExistsRevision === docRevision;
  const pdfResultIsCurrent = docRevision === undefined || pdfResultRevision === undefined || pdfResultRevision === docRevision;
  // R4k: the result belongs to the choices it was made with. Any change to any of them (mode, name, threads, hidden text, flags,
  // comments of the assistant) hides it at once and drops it; the link is gone, so the old file cannot be downloaded under new choices.
  const choicesKey = JSON.stringify([mode, lawyerAuthor.trim(), includeAssistantComments, selection.chosen, selection.fingerprints, hiddenDecision, confirmedFlags, confirmedAuthorAliases ?? []]);
  const [resultKey, setResultKey] = useState<string | undefined>(undefined);
  // Hydrogen QA P1-1: first-run export without --author remembers the name and auto-adds "Prawnik" to
  // confirmedAuthorAliases over WebSocket; preserve the just-returned result banner instead of wiping it.
  const autoPromotedPrawnikKeyRef = useRef<string | null>(null);
  const resultMatchesChoices =
    resultKey === undefined
    || resultKey === choicesKey
    || autoPromotedPrawnikKeyRef.current === choicesKey;
  const docxExistsMatchesChoices = docxExistsKey === undefined || docxExistsKey === choicesKey;
  const pdfResultMatchesChoices = pdfResultKey === undefined || pdfResultKey === choicesKey;
  useEffect(() => {
    if (resultKey !== undefined && resultKey !== choicesKey) {
      if (autoPromotedPrawnikKeyRef.current === choicesKey) {
        autoPromotedPrawnikKeyRef.current = null;
        setResultKey(choicesKey);
      } else {
        autoPromotedPrawnikKeyRef.current = null;
        setResult(null);
        setResultKey(undefined);
      }
    }
    if (docxExistsKey !== undefined && docxExistsKey !== choicesKey) {
      setDocxExists(null);
      setDocxExistsKey(undefined);
      setDocxOverwrite(false);
    }
    if (pdfResultKey !== undefined && pdfResultKey !== choicesKey) {
      setPdfResult(null);
      setPdfResultKey(undefined);
      setPdfOverwrite(false);
    }
  }, [resultKey, docxExistsKey, pdfResultKey, choicesKey]);
  const result = lastResult?.mode === mode && resultIsCurrent && resultMatchesChoices ? lastResult : null;
  const resultIsStale = lastResult?.mode === mode && !resultIsCurrent && resultMatchesChoices;
  const docxExistsResult = docxExists?.mode === mode && docxExistsIsCurrent && docxExistsMatchesChoices ? docxExists : null;
  const pdfResult = mode === 'clean' && lastPdfResult && pdfResultIsCurrent && pdfResultMatchesChoices ? lastPdfResult : null;
  const pdfResultIsStale = mode === 'clean' && lastPdfResult?.ok === true && !pdfResultIsCurrent && pdfResultMatchesChoices;

  const stem = fileName.replace(/\.docx$/i, '');
  const trimmedAuthor = lawyerAuthor.trim();

  const cleanExportChanges = useMemo(() => {
    const seen = new Set<string>();
    return trackedChanges.filter((change) => {
      if (!isCleanExportBlockedByChange(change, defaultAuthor || 'Prawnik', ownAuthors) || seen.has(change.changeId)) return false;
      seen.add(change.changeId);
      return true;
    });
  }, [trackedChanges, defaultAuthor, ownAuthors]);

  const foreignByAuthor = useMemo(() => {
    const map = new Map<string, TrackedChangeSummary[]>();
    for (const ch of cleanExportChanges) {
      const list = map.get(ch.author) ?? [];
      list.push(ch);
      map.set(ch.author, list);
    }
    return Array.from(map.entries());
  }, [cleanExportChanges]);

  const commentsByAuthor = new Map<string, number>();
  let commentCount = 0;
  if (mode === 'clean') {
    for (const thread of comments) {
      for (const entry of [thread, ...thread.replies]) {
        const author = entry.author.trim() || 'autor nieznany';
        commentsByAuthor.set(author, (commentsByAuthor.get(author) ?? 0) + 1);
        commentCount += 1;
      }
    }
  }

  const cleanBlockerRef = useRef<HTMLDivElement>(null);
  const isCleanHardBlocked = mode === 'clean' && cleanExportChanges.length > 0;
  useEffect(() => {
    if (mode === 'clean' && isCleanHardBlocked) {
      cleanBlockerRef.current?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  }, [mode, isCleanHardBlocked]);
  const listedBlockers = mode === 'clean'
    ? (cleanExportBlockers ?? clientExportBlockers)
    : (includeAssistantComments || chosenThreads.length > 0) && clientExportBlockersWithComments ? clientExportBlockersWithComments : clientExportBlockers;
  // The sentence about hidden text stays in the list until the lawyer decides on this screen.
  const exportBlockers = hiddenDecision && hiddenText ? listedBlockers?.filter((message) => message !== hiddenText.message) : listedBlockers;

  const openCitationTypes = openVerificationFlags > 0 ? describeOpenCitationTypes(trackedChanges, comments) : '';
  const assistantName = isAssistantName(trimmedAuthor);
  const authorValidationError =
    trimmedAuthor.length > 0 && !assistantName
      ? (!effectiveAuthorConfigured && trimmedAuthor.toLowerCase() === 'prawnik'
          ? 'Wpisz swoje prawdziwe imię i nazwisko prawnika (zamiast ogólnej etykiety „Prawnik”).'
          : validateLawyerAuthorName(trimmedAuthor))
      : null;
  const canProceed =
    trimmedAuthor.length > 0 &&
    !assistantName &&
    !authorValidationError &&
    (openVerificationFlags === 0 || confirmedFlags) &&
    !isCleanHardBlocked &&
    !exportBlockers?.length &&
    exportListsReady &&
    !isExporting &&
    !isExportingPdf &&
    busyDecisionId === null;

  const pdfWarningResult =
    pdfResult && !pdfResult.ok &&
    (pdfResult.code === 'glyph_warnings' ||
      pdfResult.code === 'layout_warnings' ||
      pdfResult.code === 'font_warnings' ||
      pdfResult.code === 'export_warnings' ||
      (pdfResult.code === 'stale_warning_confirmation' && Boolean(pdfResult.warningConfirmation)))
      ? pdfResult
      : null;
  const pdfExistsResult = pdfResult && !pdfResult.ok && pdfResult.code === 'output_exists' ? pdfResult : null;
  const pdfHardRefusal =
    pdfResult && !pdfResult.ok && !pdfWarningResult && !pdfExistsResult ? pdfResult : null;
  const pdfSuccess = pdfResult && pdfResult.ok ? pdfResult : null;

  const runDecision = async (key: string, fn: () => Promise<void>) => {
    setError(null);
    setBusyDecisionId(key);
    try {
      await fn();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Nie udało się zapisać decyzji.');
    } finally {
      setBusyDecisionId(null);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!canProceed || (Boolean(docxExistsResult) && !docxOverwrite)) return;
    setError(null);
    setIsExporting(true);
    try {
      const options = exportOptionsWithConfirmation({
        mode, includeAssistantComments, includeThreadIds: chosenThreads, includeThreadFingerprints: selection.fingerprints, hiddenText: hiddenDecision ?? undefined, flagged: flaggedNow, confirmation: confirmedFlags ? confirmation : null,
      });
      autoPromotedPrawnikKeyRef.current =
        !authorConfigured && !(confirmedAuthorAliases ?? []).includes('Prawnik')
          ? JSON.stringify([mode, trimmedAuthor, includeAssistantComments, selection.chosen, selection.fingerprints, hiddenDecision, confirmedFlags, [...(confirmedAuthorAliases ?? []), 'Prawnik']])
          : null;
      const res = await onExport(mode, trimmedAuthor, {
        ...options,
        ...(Boolean(docxExistsResult) && docxOverwrite ? { overwrite: true } : {}),
      });
      setResult(res);
      setResultKey(choicesKey);
      setResultRevision(docRevision);
      setDocxExists(null);
      setDocxExistsKey(undefined);
      setDocxOverwrite(false);
    } catch (err) {
      autoPromotedPrawnikKeyRef.current = null;
      const code = (err as { code?: string } | null)?.code;
      const outputFileName = (err as { outputFileName?: string } | null)?.outputFileName;
      const message = err instanceof Error ? err.message : 'Nie udało się wyeksportować pliku.';
      if (code === 'output_exists') {
        setResult(null);
        setResultKey(undefined);
        setDocxExists({ mode, reason: message, outputFileName });
        setDocxExistsKey(choicesKey);
        setDocxExistsRevision(docRevision);
        setDocxOverwrite(false);
      } else {
        setDocxExists(null);
        setDocxExistsKey(undefined);
        setDocxOverwrite(false);
        setError(message);
      }
    } finally {
      setIsExporting(false);
    }
  };

  const outcomeRef = useRef<HTMLDivElement | null>(null);
  const outcomeKey = [
    error ?? '',
    docxExistsResult ? `docxExists:${docxExistsResult.outputFileName ?? ''}` : '',
    pdfHardRefusal ? `pdfRefusal:${pdfHardRefusal.code}` : '',
    pdfExistsResult ? `pdfExists:${pdfExistsResult.outputFileName ?? ''}` : '',
    pdfWarningResult ? `pdfWarn:${pdfWarningResult.warningConfirmation?.fingerprint ?? 'unbound'}` : '',
    pdfSuccess ? `pdfOk:${pdfSuccess.outputFileName}` : '',
    result ? `docxOk:${result.outputFileName}` : '',
  ].join('|');

  useEffect(() => {
    if (!outcomeKey.replace(/\|/g, '')) return;
    const node = outcomeRef.current;
    if (node && typeof node.scrollIntoView === 'function') {
      node.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  }, [outcomeKey]);

  const handleExportPdfClick = async (overrides: { warningConfirmation?: PdfWarningConfirmation; overwrite?: boolean } = {}) => {
    if (!canProceed || !onExportPdf || mode !== 'clean') return;
    setError(null);
    setIsExportingPdf(true);
    try {
      const cleanOpts = exportOptionsWithConfirmation({
        mode: 'clean',
        includeAssistantComments: false,
        includeThreadIds: [],
        includeThreadFingerprints: {},
        hiddenText: hiddenDecision ?? undefined,
        flagged: flaggedNow,
        confirmation: confirmedFlags ? confirmation : null,
      });
      const res = await onExportPdf(trimmedAuthor, {
        ...cleanOpts,
        overwrite: overrides.overwrite ?? pdfOverwrite,
        ...(overrides.warningConfirmation ? { warningConfirmation: overrides.warningConfirmation } : {}),
      });
      setPdfResult(res);
      setPdfResultKey(choicesKey);
      setPdfResultRevision(docRevision);
      if (res.ok) {
        setPdfOverwrite(false);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Nie udało się zapisać pliku PDF.');
    } finally {
      setIsExportingPdf(false);
    }
  };

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-labelledby="export-modal-title"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
    >
      <div className="w-full max-w-2xl max-h-[90vh] bg-card border border-rule rounded-[12px] shadow-dialog flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3 border-b border-rule flex items-center justify-between gap-4 shrink-0">
          <div>
            <h2 id="export-modal-title" className="text-dialog-title font-medium text-heading">
              Eksportuj dla klienta
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Zamknij okno eksportu"
            className="p-1.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="flex-1 min-h-0 flex flex-col overflow-hidden">
          <div className="flex-1 overflow-y-auto px-5 py-3.5 space-y-3.5 text-ui">
            {/* Open verification flags safety gate (PRD §4.6) */}
            {openVerificationFlags > 0 && (
              <div className="p-3 bg-check-soft border border-check-strong rounded-ui space-y-2">
                <div className="flex items-start gap-2">
                  <AlertTriangle
                    className="w-4 h-4 text-check shrink-0 mt-0.5"
                    aria-hidden="true"
                  />
                  <div className="text-label text-check space-y-0.5">
                    <p className="font-medium">
                      Liczba miejsc oznaczonych jako „do sprawdzenia”: {openVerificationFlags}.
                    </p>
                    {openCitationTypes && (
                      <p>Rodzaje cytowań do sprawdzenia: {openCitationTypes}.</p>
                    )}
                    <p>Sprawdź te miejsca przed wysłaniem pliku poza kancelarię.</p>
                  </div>
                </div>
                <label className="flex items-start gap-2 pt-0.5 text-label text-check cursor-pointer">
                  <input
                    type="checkbox"
                    checked={confirmedFlags}
                    onChange={(e) => setConfirmation(e.target.checked ? flaggedNow : null)}
                    className="mt-0.5 accent-check"
                  />
                  <span>
                    Potwierdzam sprawdzenie oznaczonych miejsc.
                  </span>
                </label>
              </div>
            )}

            {/* Lawyer author name input */}
            <div className="space-y-1">
              <label
                htmlFor="lawyer-author-input"
                className="block text-label font-medium text-ink"
              >
                Imię i nazwisko prawnika (zastąpi autora „Asystent” w pliku)
              </label>
              <input
                id="lawyer-author-input"
                type="text"
                value={lawyerAuthor}
                onChange={(e) => setLawyerAuthor(e.target.value)}
                placeholder="Wpisz swoje imię i nazwisko (np. adw. Anna Nowak)"
                required
                className="w-full px-3 py-1.5 field text-ui"
              />
              {!effectiveAuthorConfigured && trimmedAuthor.length === 0 ? (
                <p data-testid="export-author-required-hint" className="text-label text-check">
                  Nie ustawiono jeszcze nazwiska prawnika. Wpisz swoje imię i nazwisko — TropWord zapamięta je do kolejnych eksportów.
                </p>
              ) : null}
              {assistantName ? <p className="text-label text-danger">{assistantExportNameMessage}</p> : null}
              {authorValidationError ? <p role="alert" className="text-label text-danger">{authorValidationError}</p> : null}
            </div>

            {/* 2 Export Modes */}
            <fieldset className="space-y-2">
              <legend className="text-label font-medium text-ink mb-1">
                Tryb pliku wyjściowego
              </legend>

              <label
                className={`flex items-start gap-2.5 p-2.5 border rounded-ui cursor-pointer transition-colors ${
                  mode === 'redline'
                    ? 'border-ink bg-selected'
                    : 'border-edge hover:bg-surface'
                }`}
              >
                <input
                  type="radio"
                  name="export-mode"
                  value="redline"
                  checked={mode === 'redline'}
                  onChange={() => {
                    setMode('redline');
                    setError(null);
                  }}
                  className="mt-0.5 accent-primary"
                />
                <div className="space-y-0.5 text-label">
                  <div className="font-medium text-ink">
                    Wersja ze śledzonymi zmianami (dla drugiej strony)
                  </div>
                  <div className="font-mono text-meta text-muted">{stem}.klient.docx</div>
                  <p className="text-muted leading-snug pt-0.5">
                    {result?.mode === 'redline'
                      ? 'Ta wersja jest gotowa do pobrania.'
                      : 'Zachowuje oryginalne części dokumentu i otwarte zmiany. Zamienia wyłącznie autora Asystent na nazwisko prawnika, także w wykazie osób, komentarzach, właściwościach dokumentu i danych dodatkowych, oraz ustawia datę zmian Asystenta na czas eksportu do pełnej minuty, sekundy są pomijane.'}
                  </p>
                </div>
              </label>

              <label
                className={`flex items-start gap-2.5 p-2.5 border rounded-ui cursor-pointer transition-colors ${
                  mode === 'clean'
                    ? 'border-ink bg-selected'
                    : 'border-edge hover:bg-surface'
                }`}
              >
                <input
                  type="radio"
                  name="export-mode"
                  value="clean"
                  checked={mode === 'clean'}
                  onChange={() => {
                    setMode('clean');
                    setError(null);
                  }}
                  className="mt-0.5 accent-primary"
                />
                <div className="space-y-0.5 text-label">
                  <div className="font-medium text-ink">
                    Wersja czysta (finalna do podpisu)
                  </div>
                  <div className="font-mono text-meta text-muted">{stem}.final.docx</div>
                  <p className="text-muted leading-snug pt-0.5">
                    {result?.mode === 'clean'
                      ? 'Ta wersja jest gotowa do pobrania.'
                      : 'Przyjmuje zmiany własne i Asystenta oraz usuwa komentarze robocze.'}
                    {!result && isCleanHardBlocked && (
                      <> Eksport jest zablokowany, gdy zostaje otwarta zmiana innego autora albo zmiana, której TropWord nie potrafi rozstrzygnąć.</>
                    )}
                  </p>
                </div>
              </label>
            </fieldset>

            {mode === 'clean' && !result && (
              <p className="text-label text-ink">
                {commentCount === 0
                  ? 'Liczba komentarzy do usunięcia: 0'
                  : `Usunięte zostaną komentarze: ${commentCount} (${Array.from(commentsByAuthor,
                      ([author, count]) => commentsByAuthor.size === 1 ? author : `${author}: ${count}`).join(', ')})`}
              </p>
            )}

            {/* QA R4 round 3: the clean export merges every Assistant proposal still open; the lawyer is told how many, before. */}
            {mode === 'clean' && !result && openAssistantProposals > 0 && (
              <p role="status" data-testid="clean-open-proposals" className="text-label text-check font-medium">
                {`Nierozstrzygnięte propozycje Asystenta: ${openAssistantProposals}. Wersja czysta wprowadzi je do tekstu, tak jakby zostały przyjęte. Jeśli którejś nie chcesz, odrzuć ją przed eksportem.`}
              </p>
            )}

            {/* R-PDF-F: proactive pre-export notice when the document uses fonts outside the bundled PDF families */}
            {mode === 'clean' && onExportPdf && (missingFonts?.length ?? 0) > 0 && !pdfWarningResult && !pdfSuccess && (
              <div
                role="status"
                aria-label="Ostrzeżenie o czcionkach PDF"
                className="p-3 bg-check-soft border border-check-strong rounded-ui space-y-1 text-label text-check"
              >
                <div className="flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 text-check shrink-0 mt-0.5" aria-hidden="true" />
                  <div className="space-y-1">
                    <p className="font-medium">
                      Uwaga dla eksportu PDF: dokument używa {missingFonts!.length === 1 ? 'czcionki' : 'czcionek'} spoza zestawu PDF.
                    </p>
                    <ul className="list-disc pl-5 space-y-0.5">
                      {missingFonts!.map((font) => (
                        <li key={font.requested}>
                          {font.altName
                            ? `„${font.requested}” → zastąpiona przez ${font.substitutedWith} (wg altName: ${font.altName})`
                            : `„${font.requested}” → zastąpiona przez ${font.substitutedWith}`}
                        </li>
                      ))}
                    </ul>
                    <p>
                      Inne szerokości znaków mogą zmienić podział stron i układ podpisów. Zapis PDF nadal jest możliwy po potwierdzeniu; przed wysłaniem do klienta sprawdź wzrokowo gotowy plik PDF.
                    </p>
                  </div>
                </div>
              </div>
            )}

            {mode === 'redline' && !result && assistantCommentCount !== undefined && (
              assistantCommentCount === 0 ? (
                <p className="text-label text-ink">Liczba komentarzy Asystenta w pliku: 0.</p>
              ) : (
                <div className="p-3 border border-edge rounded-ui space-y-1.5 text-label">
                  <p className="text-ink">
                    {`Komentarze Asystenta w tej wersji: ${assistantCommentCount}. Domyślnie są wewnętrzne i nie trafią do drugiej strony.`}
                  </p>
                  <label className="flex items-start gap-2 cursor-pointer text-ink">
                    <input
                      id="include-assistant-comments"
                      name="include-assistant-comments"
                      type="checkbox"
                      checked={includeAssistantComments}
                      onChange={(e) => {
                        const checked = e.target.checked;
                        setIncludeAssistantComments(checked);
                        if (checked) setThreadsExpanded(true);
                      }}
                      className="mt-0.5 accent-primary"
                    />
                    <span>{`Dołącz komentarze Asystenta do wersji dla drugiej strony (liczba komentarzy: ${assistantCommentCount})`}</span>
                  </label>
                  {assistantThreads.length > 0 && (
                    <details
                      data-testid="export-comment-threads-details"
                      open={threadsExpanded}
                      onToggle={(e) => setThreadsExpanded(e.currentTarget.open)}
                      className="pt-1 border-t border-rule"
                    >
                      <summary className="cursor-pointer select-none text-meta font-medium text-ink hover:text-heading list-none flex items-center justify-between gap-2 py-0.5 [&::-webkit-details-marker]:hidden">
                        <span>
                          {includedThreadCount > 0
                            ? `Wybierz konkretne wątki (Wysyłasz ${includedThreadCount} z ${assistantThreads.length} komentarzy)`
                            : `Wybierz konkretne wątki (0 z ${assistantThreads.length} — pozostają wewnętrzne)`}
                        </span>
                        <ChevronDown
                          className={`w-3.5 h-3.5 text-muted shrink-0 transition-transform ${threadsExpanded ? 'rotate-180' : ''}`}
                          aria-hidden="true"
                        />
                      </summary>
                      <fieldset className="mt-1.5 space-y-1.5 pl-0.5">
                        <legend className="text-meta text-muted mb-1">
                          Albo wybierz wątki, które trafią do drugiej strony (wątek idzie w całości, razem z odpowiedziami):
                        </legend>
                        {assistantThreads.map((thread) => (
                          <label key={thread.id} className="flex items-start gap-2 cursor-pointer text-ink">
                            <input
                              id={`include-thread-${thread.id}`}
                              type="checkbox"
                              checked={includeAssistantComments || chosenThreads.includes(thread.id)}
                              disabled={includeAssistantComments}
                              onChange={(e) => {
                                if (e.target.checked) setThreadsExpanded(true);
                                setSeenThreads((prev) => {
                                  const { [thread.id]: _removed, ...rest } = prev;
                                  return e.target.checked ? { ...rest, [thread.id]: thread.fingerprint } : rest;
                                });
                              }}
                              className="mt-0.5 accent-primary"
                            />
                            <span>{`${thread.preview} (komentarze w wątku: ${thread.comments}${thread.repliesByOthers > 0 ? `, w tym odpowiedzi innych autorów: ${thread.repliesByOthers}` : ''})`}</span>
                            {selection.changed.includes(thread.id) && <span className="text-check font-medium">zmienił się — sprawdź ponownie</span>}
                          </label>
                        ))}
                      </fieldset>
                    </details>
                  )}
                  {!includeAssistantComments && chosenThreads.length > 0 && (
                    <p className="text-check">
                      {`Do drugiej strony pójdą wątki: ${chosenThreads.length} z ${assistantThreads.length}, pod nazwiskiem prawnika. Pozostałe wątki Asystenta zostaną usunięte z pliku w całości, także odpowiedzi innych autorów w tych wątkach.`}
                    </p>
                  )}
                  {includeAssistantComments && (
                    <p className="text-check">
                      {`Komentarze Asystenta (liczba komentarzy: ${assistantCommentCount}) zostaną wysłane do drugiej strony pod nazwiskiem prawnika.`}
                    </p>
                  )}
                </div>
              )
            )}

            {hiddenText && (
              <fieldset className="p-3 border border-check-strong rounded-ui space-y-1.5 text-label">
                <legend className="px-1 font-medium text-check">{`Tekst ukryty w dokumencie (liczba miejsc: ${hiddenText.places})`}</legend>
                <p className="text-ink">{`Miejsca: ${hiddenText.locations.join('; ')}. Sprawdzono przebiegi z ukrytym formatowaniem ustawionym bezpośrednio na tekście (nie w stylach): tekst, tekst usunięty, kody pól, symbole i tekst równań.`}</p>
                {(hiddenText.previews ?? []).length > 0 && (
                  <ul id="hidden-text-previews" className="list-disc pl-5 text-ink break-words">
                    {(hiddenText.previews ?? []).map((preview) => <li key={preview}>{preview}</li>)}
                  </ul>
                )}
                <label className="flex items-start gap-2 cursor-pointer text-ink">
                  <input type="radio" name="hidden-text" id="hidden-text-remove" checked={hiddenDecision?.action === 'remove'}
                    onChange={() => setHiddenChoice({ action: 'remove', fingerprint: hiddenText.fingerprint })} className="mt-0.5 accent-primary" />
                  <span>Usuń ukryty tekst z pliku dla drugiej strony (kopia robocza zostaje bez zmian)</span>
                </label>
                <label className="flex items-start gap-2 cursor-pointer text-ink">
                  <input type="radio" name="hidden-text" id="hidden-text-keep" checked={hiddenDecision?.action === 'keep'}
                    onChange={() => setHiddenChoice({ action: 'keep', fingerprint: hiddenText.fingerprint })} className="mt-0.5 accent-primary" />
                  <span>Zachowaj ukryty tekst w pliku: potwierdzam, że ma trafić do drugiej strony</span>
                </label>
              </fieldset>
            )}

            {/* R-WC5 (G4): unconfirmed default editor aliases or likely variants of lawyer's name */}
            {authorAliasWarnings && authorAliasWarnings.length > 0 && (
              <div
                role="region"
                aria-label="Ostrzeżenie o aliasach autora przed eksportem"
                data-testid="export-author-alias-warning"
                className="p-3 bg-check-soft border border-check-strong rounded-ui space-y-2 text-label text-check"
              >
                <div className="flex items-start gap-2.5">
                  <AlertTriangle className="w-4 h-4 text-check shrink-0 mt-0.5" aria-hidden="true" />
                  <p className="font-medium">
                    {authorAliasWarnings.length === 1
                      ? 'Wykryto prawdopodobny alias własnego autora z innego edytora'
                      : 'Wykryto prawdopodobne aliasy własnego autora z innego edytora'}
                  </p>
                </div>
                <div className="space-y-2.5">
                  {authorAliasWarnings.map((warning) => (
                    <div key={warning.alias} className="space-y-2">
                      <p className="text-ink leading-relaxed">{warning.message}</p>
                      {onConfirmAuthorAlias && (
                        <button
                          type="button"
                          data-testid="export-confirm-author-alias-btn"
                          data-alias={warning.alias}
                          disabled={busyDecisionId !== null || isExporting || isExportingPdf}
                          onClick={() =>
                            runDecision(`alias:${warning.alias}`, () => onConfirmAuthorAlias(warning.alias, true))
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium text-ink bg-paper enabled:hover:bg-selected border border-check-strong rounded-ui transition-colors disabled:text-muted disabled:bg-surface"
                        >
                          <Check className="w-3.5 h-3.5" aria-hidden="true" />
                          <span>{`Traktuj „${warning.alias}” jako własnego autora`}</span>
                        </button>
                      )}
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* R-WC5 (G4): confirmed own-author aliases for this document, with explicit revoke option */}
            {confirmedAuthorAliases && confirmedAuthorAliases.length > 0 && (
              <div
                data-testid="export-confirmed-author-aliases"
                className="p-3 border border-edge bg-surface rounded-ui text-label text-ink space-y-1.5"
              >
                <p className="font-medium">
                  Potwierdzone aliasy własnego autora w tym dokumencie (w .klient.docx zostaną podpisane Twoim nazwiskiem, a w .final.docx zostaną przyjęte):
                </p>
                <div className="flex flex-wrap gap-2">
                  {confirmedAuthorAliases.map((alias) => (
                    <span
                      key={alias}
                      className="inline-flex items-center gap-2 px-2.5 py-1 bg-paper border border-rule rounded-ui text-meta"
                    >
                      <span className="font-medium text-ink">{alias}</span>
                      {onConfirmAuthorAlias && (
                        <button
                          type="button"
                          data-testid="export-revoke-author-alias-btn"
                          data-alias={alias}
                          disabled={busyDecisionId !== null || isExporting || isExportingPdf}
                          onClick={() =>
                            runDecision(`revoke-alias:${alias}`, () => onConfirmAuthorAlias(alias, false))
                          }
                          className="text-danger hover:underline disabled:opacity-50"
                        >
                          Cofnij
                        </button>
                      )}
                    </span>
                  ))}
                </div>
              </div>
            )}

            {!exportListsReady && (
              <p role="status" className="text-label text-muted">Sprawdzam, czy eksport jest możliwy…</p>
            )}

            {(resultIsStale || pdfResultIsStale) && (
              <p role="status" className="text-label text-check">Dokument zmienił się po wygenerowaniu tego pliku. Wygeneruj go ponownie.</p>
            )}

            {exportBlockers?.length ? (
              <div role="alert" className="p-3 space-y-1 bg-danger-soft border border-danger-strong rounded-ui text-label text-danger">
                {exportBlockers.map((message) => <p key={message}>{message}</p>)}
              </div>
            ) : null}

            {/* PRD review pkt 1: Hard Block panel for open foreign Track Changes (NO checkbox bypass!) */}
            {isCleanHardBlocked && (
              <div
                ref={cleanBlockerRef}
                role="region"
                aria-label="Blokada eksportu czystego"
                className="p-3 bg-danger-soft border border-danger-strong rounded-ui space-y-2.5"
              >
                <div className="flex items-start gap-2.5">
                  <Lock className="w-4 h-4 text-danger shrink-0 mt-0.5" aria-hidden="true" />
                  <div className="text-label text-danger space-y-1">
                    <p className="font-medium">
                      Eksport czysty zablokowany (liczba zmian: {cleanExportChanges.length})
                    </p>
                  </div>
                </div>

                {/* Individual foreign changes list (kto, gdzie, co + Przyjmij / Odrzuć) */}
                <div className="divide-y divide-danger-strong border border-danger-strong rounded-ui bg-paper">
                  {cleanExportChanges.map((ch) => (
                    <div key={ch.changeId} className="p-3 text-label space-y-2">
                      <div className="flex items-center justify-between gap-2 text-meta text-muted">
                        <div className="flex items-center flex-wrap gap-x-1.5 gap-y-0.5">
                          <span className="font-medium text-ink">{ch.author}</span>
                          <span aria-hidden="true">·</span>
                          <span className="font-mono text-muted" title={ch.anchorId} data-anchor-id={ch.anchorId}>{humanLocationLabel(ch.locationLabel, ch.anchorId, anchorLabel)}</span>
                          {ch.needsVerification && (
                            <span className="px-1.5 py-0.5 text-meta font-medium text-check bg-check-strong border border-check-strong rounded-ui">Do sprawdzenia</span>
                          )}
                        </div>
                      </div>

                      <div className="flex flex-col gap-2 sm:flex-row sm:items-start">
                        <div className="min-w-0 flex-1 space-y-1 doc-prose text-label whitespace-pre-wrap wrap-anywhere">
                          {ch.oldText && (
                            <p className="text-danger bg-danger-soft px-2 py-0.5 rounded-ui">
                              <span className="font-medium">Przed zmianą:</span>{' '}
                              <span className="line-through">{ch.oldText}</span>
                            </p>
                          )}
                          {ch.newText && (
                            <p className="text-confirm bg-confirm-soft px-2 py-0.5 rounded-ui">
                              <span className="font-medium">Po zmianie:</span>{' '}
                              {ch.newText}
                            </p>
                          )}
                        </div>

                        {ch.resolutionMessage ? (
                          <p className="text-danger">{humanLocationLabel(ch.resolutionMessage, ch.anchorId, anchorLabel)}</p>
                        ) : (
                          <div className="flex shrink-0 flex-wrap items-center gap-2">
                            {isChangeActionAvailable(ch, 'accept') && (
                              <button
                                type="button"
                                disabled={busyDecisionId !== null}
                                onClick={() =>
                                  runDecision(`accept:${ch.changeId}`, () => onAcceptChange(ch.changeId))
                                }
                                className="inline-flex items-center gap-1 px-2.5 py-1 text-meta font-medium text-confirm bg-confirm-soft enabled:hover:bg-confirm-strong border border-confirm-strong rounded-ui transition-colors disabled:text-muted disabled:bg-surface"
                              >
                                <Check className="w-3 h-3" aria-hidden="true" />
                                <span>Przyjmij</span>
                              </button>
                            )}
                            {isChangeActionAvailable(ch, 'reject') && (
                              <button
                                type="button"
                                disabled={busyDecisionId !== null}
                                onClick={() =>
                                  runDecision(`reject:${ch.changeId}`, () => onRejectChange(ch.changeId))
                                }
                                className="inline-flex items-center gap-1 px-2.5 py-1 text-meta font-medium text-danger bg-paper enabled:hover:bg-danger-soft border border-rule enabled:hover:border-danger-strong rounded-ui transition-colors disabled:text-muted disabled:bg-surface"
                              >
                                <X className="w-3 h-3" aria-hidden="true" />
                                <span>Odrzuć</span>
                              </button>
                            )}
                          </div>
                        )}
                      </div>
                    </div>
                  ))}
                </div>

                {/* Per-author bulk decision buttons */}
                <div className="flex flex-wrap gap-2">
                  {foreignByAuthor.map(([author, changes]) => {
                    const canAccept = changes.some((change) => isChangeActionAvailable(change, 'accept'));
                    const canReject = changes.some((change) => isChangeActionAvailable(change, 'reject'));
                    const flaggedCount = changes.filter((change) => change.needsVerification).length;
                    if (!canAccept && !canReject) return null;
                    return (
                      <div className="flex flex-wrap gap-2" key={author}>
                        {canAccept && (
                          <button
                            type="button"
                            disabled={busyDecisionId !== null || flaggedCount > 0}
                            title={flaggedCount > 0 ? 'Zmiany oznaczone jako „do sprawdzenia” rozstrzygnij pojedynczo.' : undefined}
                            onClick={() => runDecision(`accept-all:${author}`, () => onAcceptAllByAuthor(author))}
                            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium text-confirm bg-paper enabled:hover:bg-confirm-soft border border-confirm-strong rounded-ui transition-colors disabled:text-muted disabled:bg-surface"
                          >
                            <CheckCheck className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>{`Przyjmij zmiany autora ${author}`}</span>
                          </button>
                        )}
                        {canReject && (
                          <button
                            type="button"
                            disabled={busyDecisionId !== null}
                            onClick={() => runDecision(`reject-all:${author}`, () => onRejectAllByAuthor(author))}
                            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium text-danger bg-paper enabled:hover:bg-danger-strong border border-danger-strong rounded-ui transition-colors disabled:text-muted disabled:bg-surface"
                          >
                            <X className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>{`Odrzuć zmiany autora ${author}`}</span>
                          </button>
                        )}
                        {canAccept && flaggedCount > 0 && (
                          <p className="basis-full text-meta text-danger">
                            {`Liczba zmian autora „${author}” oznaczonych jako „do sprawdzenia”: ${flaggedCount}. Przyjmij je pojedynczo przy każdej zmianie.`}
                          </p>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            <div ref={outcomeRef} className="space-y-4">
            {error && (
              <p className="text-label text-danger bg-danger-soft border border-danger-strong rounded-ui px-3 py-2">
                {error}
              </p>
            )}

            {/* R-UX2: .klient.docx / .final.docx already exists — requires explicit overwrite checkbox */}
            {docxExistsResult && (
              <div role="alert" className="p-3.5 text-label text-danger bg-danger-soft border border-danger-strong rounded-ui space-y-2.5">
                <p>{docxExistsResult.reason}</p>
                <label className="flex items-start gap-2 cursor-pointer text-ink">
                  <input
                    type="checkbox"
                    checked={docxOverwrite}
                    onChange={(e) => setDocxOverwrite(e.target.checked)}
                    className="mt-0.5 accent-primary"
                  />
                  <span>{`Nadpisz istniejący plik ${docxExistsResult.outputFileName ?? `${stem}${mode === 'redline' ? '.klient.docx' : '.final.docx'}`}`}</span>
                </label>
              </div>
            )}

            {/* R6c: PDF hard refusal (no override allowed) */}
            {pdfHardRefusal && (
              <div role="alert" className="p-3.5 text-label text-danger bg-danger-soft border border-danger-strong rounded-ui">
                <p>{pdfHardRefusal.reason}</p>
              </div>
            )}

            {/* R6c: PDF already exists — requires explicit overwrite checkbox */}
            {pdfExistsResult && (
              <div role="alert" className="p-3.5 text-label text-danger bg-danger-soft border border-danger-strong rounded-ui space-y-2.5">
                <p>{pdfExistsResult.reason}</p>
                <label className="flex items-start gap-2 cursor-pointer text-ink">
                  <input
                    type="checkbox"
                    checked={pdfOverwrite}
                    onChange={(e) => setPdfOverwrite(e.target.checked)}
                    className="mt-0.5 accent-primary"
                  />
                  <span>{`Nadpisz istniejący plik ${pdfExistsResult.outputFileName ?? `${stem}.final.pdf`}`}</span>
                </label>
              </div>
            )}

            {/* R6c: PDF warnings (unencodable glyphs, missing PDF fonts and/or header/footer overlap); action button is pinned in footer */}
            {pdfWarningResult && (
              <div role="alert" className="p-4 bg-check-soft border border-check-strong rounded-ui space-y-2 text-label text-check">
                <div className="flex items-start gap-2.5">
                  <AlertTriangle className="w-4 h-4 text-check shrink-0 mt-0.5" aria-hidden="true" />
                  <div className="space-y-1.5">
                    {(pdfWarningResult.warnings && pdfWarningResult.warnings.length > 0
                      ? pdfWarningResult.warnings
                      : [pdfWarningResult.reason]
                    ).map((msg) => (
                      <p key={msg}>{msg}</p>
                    ))}
                  </div>
                </div>
              </div>
            )}

            {/* R6c: PDF success panel with download link */}
            {pdfSuccess && (
              <div className="p-4 bg-confirm-soft border border-confirm-strong rounded-ui space-y-2.5 text-label">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-medium text-confirm flex items-center gap-1.5">
                    <CheckCircle2 className="w-4 h-4 text-confirm" aria-hidden="true" />
                    <span>Zapisano: {pdfSuccess.outputFileName}</span>
                  </span>
                  <span className="font-mono text-confirm tabular-nums">
                    {(pdfSuccess.sizeBytes / 1024).toFixed(1)} KB
                  </span>
                </div>
                <div className="text-confirm space-y-1">
                  <p>{`Liczba stron: ${pdfSuccess.pageCount}. Plik powstał z czystej wersji dokumentu, bez śledzonych zmian i komentarzy.`}</p>
                  {pdfSuccess.warnings.map(stripStalePdfConfirmationPrompt).map((msg) => (
                    <p key={msg} className="text-check">{msg}</p>
                  ))}
                  <div className="font-mono text-meta text-confirm">
                    Oryginał SHA-256 ({pdfSuccess.originalSha256.slice(0, 14)}…):{' '}
                    {pdfSuccess.originalIntact ? '1:1 nietknięty' : 'UWAGA: zmieniony'}
                  </div>
                </div>
                <div className="pt-1">
                  <a
                    href={pdfSuccess.downloadUrl}
                    download={pdfSuccess.outputFileName}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium text-on-primary bg-confirm hover:bg-primary rounded-ui transition-colors"
                  >
                    <Download className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Pobierz {pdfSuccess.outputFileName}</span>
                  </a>
                </div>
              </div>
            )}

            {/* Export Verification Proof */}
            {result && (
              <div className="p-4 bg-confirm-soft border border-confirm-strong rounded-ui space-y-2.5 text-label">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-medium text-confirm flex items-center gap-1.5">
                    <CheckCircle2 className="w-4 h-4 text-confirm" aria-hidden="true" />
                    <span>Wygenerowano: {result.outputFileName}</span>
                  </span>
                  <span className="font-mono text-confirm tabular-nums">
                    {(result.sizeBytes / 1024).toFixed(1)} KB
                  </span>
                </div>

                <div className="text-confirm space-y-1">
                  <div className="flex items-center gap-1.5">
                    <ShieldCheck className="w-3.5 h-3.5 text-confirm shrink-0" aria-hidden="true" />
                    <span>
                      Kontrola pliku ({polishCount(result.leakAudit.scannedFiles, 'część', 'części', 'części')}).
                      Liczba blokujących wyników skanu pakietu (pary część–ciąg): <strong>{result.leakAudit.leaks.length}</strong>,
                      w tym dotyczących nazwy „{result.authorMappedFrom}”: <strong>{result.assistantLeakCount}</strong>.
                    </span>
                  </div>
                  {result.mode === 'clean' ? (
                    <p>Plik nie zawiera śledzonych zmian ani komentarzy.</p>
                  ) : (
                    <>
                      {result.authorRemappedCount > 0 && (
                        <p>Nazwę autora „{result.authorMappedFrom}” zamieniono na „{result.authorMappedTo}”.</p>
                      )}
                      {result.authorRemappedCount > 0 && result.revisionDateUpdatedCount > 0 && (
                        <p>Data nadana zmianom tego autora: {formatLocalDateTime(result.exportDateMinute)}</p>
                      )}
                      <p>Usunięto z pliku dane o edycji w Wordzie (liczba wpisów: {result.rsidStrippedCount}).</p>
                      {(result.assistantCommentsExcluded ?? 0) > 0 && (
                        <p>{`Komentarze Asystenta pominięte w pliku: ${result.assistantCommentsExcluded}.`}</p>
                      )}
                      {(result.assistantCommentsIncluded ?? 0) > 0 && (
                        <p>{`Komentarze Asystenta w pliku, pod nazwiskiem „${result.authorMappedTo}”: ${result.assistantCommentsIncluded}.`}</p>
                      )}
                    </>
                  )}
                  {(result.leakAudit.reported?.length ?? 0) > 0 && (
                    <p>{`W treści lub w nazwach stylów pliku występują ciągi z listy kontrolnej (liczba par plik–ciąg: ${result.leakAudit.reported?.length}). To nie blokuje eksportu.`}</p>
                  )}
                  <div className="font-mono text-meta text-confirm">
                    Oryginał SHA-256 ({result.originalSha256.slice(0, 14)}…):{' '}
                    {result.originalIntact ? '1:1 nietknięty' : 'UWAGA: zmieniony'}
                  </div>
                </div>

                <div className="pt-1">
                  <a
                    href={result.downloadUrl}
                    download={result.outputFileName}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium text-on-primary bg-confirm hover:bg-primary rounded-ui transition-colors"
                  >
                    <Download className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Pobierz {result.outputFileName}</span>
                  </a>
                </div>
              </div>
            )}
            </div>
            {openLawyerTasksCount > 0 && (
              <p
                data-testid="export-lawyer-tasks-reassurance"
                className="text-meta text-muted flex items-center gap-1.5 pt-1"
              >
                <Lock className="w-3.5 h-3.5 shrink-0" style={{ color: 'var(--tw-task)' }} aria-hidden="true" />
                <span>
                  {`Masz ${openLawyerTasksCount} ${
                    openLawyerTasksCount === 1
                      ? 'otwarte zadanie'
                      : openLawyerTasksCount % 10 >= 2 &&
                          openLawyerTasksCount % 10 <= 4 &&
                          (openLawyerTasksCount % 100 < 10 || openLawyerTasksCount % 100 >= 20)
                        ? 'otwarte zadania'
                        : 'otwartych zadań'
                  } dla Asystenta — pozostają prywatne i nie trafią do żadnego pliku.`}
                </span>
              </p>
            )}
          </div>

          {/* Pinned Footer Buttons */}
          <div className="px-5 py-2.5 border-t border-rule bg-surface shrink-0 flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3.5 py-1.5 text-label font-medium text-ink hover:bg-selected rounded-ui transition-colors"
            >
              Zamknij
            </button>
            <button
              type="submit"
              disabled={!canProceed || (Boolean(docxExistsResult) && !docxOverwrite)}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-label font-medium action-primary transition-colors"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              <span>
                {isExporting
                  ? 'Eksportowanie…'
                  : mode === 'redline'
                    ? 'Generuj .klient.docx'
                    : 'Generuj .final.docx'}
              </span>
            </button>
            {mode === 'clean' && onExportPdf && (
              pdfWarningResult ? (
                <button
                  type="button"
                  disabled={!canProceed || !pdfWarningResult.warningConfirmation}
                  onClick={() =>
                    void handleExportPdfClick({
                      warningConfirmation: pdfWarningResult.warningConfirmation,
                    })
                  }
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-label font-medium text-on-primary bg-check hover:bg-primary rounded-ui transition-colors disabled:opacity-50"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>{isExportingPdf ? 'Zapisywanie PDF…' : 'Zapisz mimo to'}</span>
                </button>
              ) : (
                <button
                  type="button"
                  disabled={!canProceed || (Boolean(pdfExistsResult) && !pdfOverwrite)}
                  onClick={() => void handleExportPdfClick()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-label font-medium text-ink bg-paper hover:bg-selected border border-rule rounded-ui transition-colors disabled:text-muted disabled:bg-surface"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>{isExportingPdf ? 'Zapisywanie PDF…' : 'Zapisz PDF'}</span>
                </button>
              )
            )}
          </div>
        </form>
      </div>
    </div>
  );
}
