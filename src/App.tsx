import { lazy, startTransition, Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { AlertCircle, ArrowLeft, CheckCircle2, Download, Eye, X } from 'lucide-react';
import type {
  DocumentModel,
  CommentThread,
  DocumentSnapshot,
  ExportMode,
  ExportOptions,
  ExportPdfOptions,
  ExternalChangeNotice,
  LawyerInstructionView,
  LegalAuditReport,
  RedlinePreviewData,
  SessionLogEntry,
  WorkMode,
} from './core/types';
import {
  HUB_SESSION_LOST_MESSAGE,
  HUB_SESSION_RESTORED_MESSAGE,
  hubClient,
  hubErrorText,
  planSessionRecovery,
  reopenPathFor,
  SESSION_LOST_MESSAGE,
  type HubConnectionState,
  type StateStamp,
} from './api/hub-client';
import { createDocStateGate, type DocStateGate } from './api/doc-state-gate';
import type { FolioDocumentViewHandle } from './components/FolioDocumentView';
import type { RedlinePreviewHandle } from './components/RedlinePreviewView';

/** R3g: input refused in the old document while a switch was in progress (it is in no document). */
export const SWITCH_DROPPED_MESSAGE = (count: number) =>
  t`Nie przyjęto znaków wpisanych podczas przełączania dokumentu (liczba odrzuconych naciśnięć klawiszy, wpisanych tekstów, wklejeń lub upuszczeń: ${count}). Tych znaków nie ma w żadnym dokumencie; jeśli były potrzebne, otwórz poprzedni dokument i wpisz je ponownie.`;

/** R3h item 2: an action that reads the hub's copy, refused because the window's edits are not in the hub yet. */
export const FLUSH_REFUSED_MESSAGE = (action: string) =>
  t`${action}: poprawki z okna nie są jeszcze zapisane w Hubie (zapis nie powiódł się albo okno pokazuje konflikt), więc wynik by ich nie zawierał. Poczekaj na „Poprawki zapisane w Hubie” i spróbuj ponownie.`;

/** R3h item 5: input on the connecting screen (before the window listens). */
export const CONNECTING_DROPPED_MESSAGE = (count: number) =>
  t`Nie przyjęto znaków wpisanych podczas łączenia z Hubem (liczba odrzuconych naciśnięć klawiszy, wpisanych tekstów, wklejeń lub upuszczeń: ${count}). Wpisz je ponownie w dokumencie.`;

/** QA P1-3: "Przeładuj z dysku" while the editor window holds the lawyer's unsaved edits. */
export const RELOAD_WINDOW_EDITS_WARNING =
  msg('Uwaga: w oknie edytora są niezapisane poprawki prawnika (wpisane w tym oknie, jeszcze nieprzyjęte przez Hub). Przeładowanie z dysku je usunie i nie da się ich potem odzyskać. Jeśli chcesz je zachować, anuluj i najpierw pobierz swoją wersję z okna (przycisk „Pobierz moją wersję (.docx)”) albo zapisz sesję jako kopię.');

/** QA P1-3: the confirmation text for "Przeładuj z dysku". `hubMessage`: the hub's 409 about Assistant changes (null
 * before the hub was asked); `windowEdits`: the editor window holds the lawyer's unsaved edits.
 */
export function reloadFromDiskQuestion(windowEdits: boolean, hubMessage: string | null): string {
  if (hubMessage === null) {
    return t`${t(RELOAD_WINDOW_EDITS_WARNING)}\n\nPrzeładować dokument z dysku i odrzucić niezapisane poprawki z okna?`;
  }
  return windowEdits
    ? t`${tm(hubMessage)}\n\n${t(RELOAD_WINDOW_EDITS_WARNING)}\n\nPrzeładować z dysku i odrzucić te zmiany oraz niezapisane poprawki z okna?`
    : t`${tm(hubMessage)}\n\nPrzeładować z dysku i odrzucić te zmiany?`;
}

/**
 * QA R2 NEW-3: honest banner text when the hub restarted and reopening the shown file failed (e.g. file removed on
 * disk). Never claims unsaved window edits exist when the window holds none.
 */
export function hubSessionReopenFailedMessage(fileName: string, detail: string, hasWindowEdits: boolean): string {
  const head = t`Hub TropWord został zrestartowany i nie udało się ponownie otworzyć dokumentu „${fileName}”${detail ? ` (${detail})` : ''}.`;
  return hasWindowEdits
    ? t`${head} Twoje poprawki z okna nie zostały zapisane: pobierz swoją wersję z okna (.docx) i otwórz dokument ponownie z listy.`
    : t`${head} W tym oknie nie ma niezapisanych poprawek, ale sesja w Hubie nie jest otwarta — możesz pobrać kopię z okna (.docx) albo otworzyć inny dokument z listy.`;
}

/** QA P2: one notice after accepting several Assistant changes at once (the single-change notice stays unchanged). */
export const ACCEPTED_MANY_MESSAGE = (count: number) =>
  t`Przyjęto ${countText(count, 'zmianę', 'zmiany', 'zmian')}. ${count === 1 ? t('Decyzja została zapisana') : t('Decyzje zostały zapisane')} w historii dokumentu.`;

/** R3h item 4: the document the window last showed (this tab only); a reload reopens it. */
const WINDOW_DOC_KEY = 'lexdocx.window.docId';
/** Zadania dla Asystenta (1A): opt-out toggle persisted in localStorage (default on). */
const SHARE_SELECTION_KEY = 'tropword.shareSelectionWithAssistant';
const readShareSelectionPref = (): boolean => {
  try {
    return window.localStorage.getItem(SHARE_SELECTION_KEY) !== 'false';
  } catch {
    return true;
  }
};
/** Zadania dla Asystenta: auto-dispatch newly added task when an Assistant watcher is listening (default off = manual batch). */
const AUTO_SEND_TASKS_KEY = 'tropword.autoSendTasks';
const readAutoSendTasksPref = (): boolean => {
  try {
    return window.localStorage.getItem(AUTO_SEND_TASKS_KEY) === 'true';
  } catch {
    return false;
  }
};
/** D15: the hub's sentence about a comment kept where the decided text was ("Komentarz … zostawiono w akapicie N."), after the window's own words. It comes from the reply's `retainedCommentsNote`, not from decisionMessage. */
export const withKeptCommentNote = (message: string, retainedCommentsNote?: string): string =>
  retainedCommentsNote ? `${message} ${retainedCommentsNote}` : message;

const readWindowDoc = () => {
  try {
    return window.sessionStorage.getItem(WINDOW_DOC_KEY);
  } catch {
    return null;
  }
};

/** R3f item B: the folio window could not save its pending edits; the document is not left. */
export const LEAVE_REFUSED_MESSAGE = msg('Nie opuszczono dokumentu: poprawek z okna nie udało się zapisać w Hubie (Hub nie potwierdził zapisu albo okno pokazuje konflikt). Zostajesz w tym dokumencie, żeby poprawki nie zniknęły; pobierz swoją wersję albo spróbuj ponownie.');

const FolioDocumentView = lazy(() => import('./components/FolioDocumentView').then((m) => ({ default: m.FolioDocumentView })));
const RedlinePreviewView = lazy(() => import('./components/RedlinePreviewView').then((m) => ({ default: m.RedlinePreviewView })));
import { TopBar, type FolioSyncBannerState } from './components/TopBar';
import { collapseCompanionParagraphMarks } from './components/review-flow';
import { InspectorPanel } from './components/InspectorPanel';
import { RedlinePreviewPanel } from './components/RedlinePreviewPanel';
const ExportClientModal = lazy(() => import('./components/ExportClientModal').then((m) => ({ default: m.ExportClientModal })));
const McpConnectModal = lazy(() => import('./components/McpConnectModal').then((m) => ({ default: m.McpConnectModal })));
import { DocumentPickerModal } from './components/DocumentPickerModal';
const NewDocumentModal = lazy(() => import('./components/NewDocumentModal').then((m) => ({ default: m.NewDocumentModal })));
const CompareVersionsModal = lazy(() => import('./components/CompareVersionsModal').then((m) => ({ default: m.CompareVersionsModal })));
import { ShortcutsHelpModal } from './components/ShortcutsHelpModal';
import type { CommandPaletteItem } from './components/CommandPaletteModal';
const CommandPaletteModal = lazy(() => import('./components/CommandPaletteModal').then((m) => ({ default: m.CommandPaletteModal })));
import { isEditableTarget } from './components/review-flow';
import { useReviewFlow } from './components/useReviewFlow';
import { useStableHandler } from './components/useStableHandler';
import { formatSelectionReference, formatTasksForAssistant } from './core/lawyer-tasks';
import type { CapturedBodySelection } from './components/selection-capture';
import { focusIsFree } from './components/useModalFocus';
import type { LawyerTasksSectionProps, TaskComposerTarget } from './components/inspector/LawyerTasksSection';
import { isDarkThemeActive, toggleThemePreference } from './theme';
import { NoticeHost } from './components/NoticeHost';
import { dismissNotice, dismissNoticeIf, getNoticeSnapshot, pushNotice } from './app/notice-store';
import { useCompareFlow } from './app/useCompareFlow';
import {
  INSPECTOR_WIDTH_DEFAULT,
  INSPECTOR_WIDTH_MAX,
  INSPECTOR_WIDTH_MIN,
  INSPECTOR_WIDTH_STEP,
  useInspectorLayout,
} from './app/useInspectorLayout';
import { useModalFlags } from './app/useModalFlags';
import { AnchorLabelContext, makeAnchorLabeler } from './components/para-label';
import { EmptyWorkspaceView } from './components/EmptyWorkspaceView';
import { useWorkspaceFiles } from './app/useWorkspaceFiles';
import { countText, msg, setLang, t, tm, useLang } from './i18n';


export default function App() {
  const lang = useLang();
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [emptyWorkspaceError, setEmptyWorkspaceError] = useState<string | null>(null);
  const [wsConnected, setWsConnected] = useState(false);
  const [connectionState, setConnectionState] = useState<HubConnectionState>('reconnecting');
  /** True once the hub has answered the boot request: the editing window is listening and the input guard below hands over to it. */
  const [windowReady, setWindowReady] = useState(false);
  const folioRef = useRef<FolioDocumentViewHandle>(null);
  const redlinePreviewRef = useRef<RedlinePreviewHandle>(null);
  const redlineSeq = useRef(0);
  const [redlinePreview, setRedlinePreview] = useState<RedlinePreviewData | null>(null);
  const [redlineActiveChangeId, setRedlineActiveChangeId] = useState<string | null>(null);
  const [isOpeningRedline, setIsOpeningRedline] = useState(false);
  /** R3g: every committed switch gets a number; only the newest one may change the document shown. */
  const switchSeq = useRef(0);
  const pendingAgentSwitchDocId = useRef<string | null>(null);
  const [switchDropped, setSwitchDropped] = useState(0);
  /** R3h item 5: input before the window's choke point listens (connecting screen, editor chunk loading). */
  const [inputGuarded, setInputGuarded] = useState(false);
  const [connectingDropped, setConnectingDropped] = useState(0);
  const shownDocId = useRef<string | null>(null);

  const { workspaceDir, setWorkspaceDir, workspaceFiles, setWorkspaceFiles, redlineFiles, setRedlineFiles, sentFiles, setSentFiles, refreshWorkspaceList } = useWorkspaceFiles();
  const [hubPort, setHubPort] = useState<number | undefined>(() => {
    if (typeof window === 'undefined') return undefined;
    const p = Number(window.location.port);
    return Number.isInteger(p) && p > 0 ? p : undefined;
  });
  const [mcpBinPath, setMcpBinPath] = useState<string | undefined>(undefined);
  const [desktopBundle, setDesktopBundle] = useState(false);
  const [defaultAuthor, setDefaultAuthor] = useState('');
  const [authorConfigured, setAuthorConfigured] = useState(false);

  const [model, setModel] = useState<DocumentModel | null>(null);
  const [snapshot, setSnapshot] = useState<DocumentSnapshot | null>(null);
  const [audit, setAudit] = useState<LegalAuditReport | null>(null);
  const [logs, setLogs] = useState<SessionLogEntry[]>([]);

  const [isAcceptingAllAi, setIsAcceptingAllAi] = useState(false);
  const {
    sidebarOpen,
    setSidebarOpen,
    sidebarOpenRef,
    inspectorWidth,
    isResizingInspector,
    beginInspectorResize,
    updateInspectorWidth,
    outlineOpen,
    setOutlineOpen,
    formattingOpen,
    setFormattingOpen,
  } = useInspectorLayout();
  const [isDarkTheme, setIsDarkTheme] = useState<boolean>(() => isDarkThemeActive());
  const [folioSync, setFolioSync] = useState<FolioSyncBannerState | null>(null);
  const [filterFocusNonce, setFilterFocusNonce] = useState(0);
  const autoCollapsedSidebarForCommentsRef = useRef(false);
  const [inspectorTab, setInspectorTab] = useState<'changes' | 'audit'>('changes');
  const [activeChangeId, setActiveChangeId] = useState<string | null>(null);
  const [editorHasFocus, setEditorHasFocus] = useState(false);
  const [shareSelectionWithAssistant, setShareSelectionWithAssistant] = useState<boolean>(readShareSelectionPref);
  const [autoSendTasks, setAutoSendTasks] = useState<boolean>(readAutoSendTasksPref);
  const [assistantListenerCount, setAssistantListenerCount] = useState(0);
  const [t3ThreadBound, setT3ThreadBound] = useState(false);
  const [claudeHookConnected, setClaudeHookConnected] = useState(false);
  const [hasCurrentSelection, setHasCurrentSelection] = useState(false);
  /** Passage of the unfinished task, per document: another document on screen does not discard it. */
  const [composerTargets, setComposerTargets] = useState<Readonly<Record<string, TaskComposerTarget>>>({});
  const composerDrafts = useRef(new Map<string, string>()).current;
  const composerTarget = (model && composerTargets[model.docId]) || null;
  const setComposerTarget = (docId: string, target: TaskComposerTarget | null) =>
    setComposerTargets(({ [docId]: _previous, ...others }) => (target ? { ...others, [docId]: target } : others));
  const deletedTaskUndoStackRef = useRef<Array<{ docId: string; taskId: string; seq: number }>>([]);
  const deleteUndoNoticeIdRef = useRef<number | null>(null);
  const [isSaving, setIsSaving] = useState(false);
  const [isAuditing, setIsAuditing] = useState(false);

  const {
    showExportModal, showMcpModal, showDocPicker, showNewDocModal, showCommandPalette,
    setShowExportModal, setShowMcpModal, setShowDocPicker, setShowNewDocModal, setShowCommandPalette,
    openExportModal, openMcpModal, openCommandPalette,
  } = useModalFlags();
  const hasOpenAssistantChanges = useMemo(
    () => Boolean(snapshot?.trackedChanges.some((c) => c.author === 'Asystent' && !c.approved)),
    [snapshot?.trackedChanges],
  );
  // EKS-08 + Stage 3 #3: a snapshot sent after an operation does not carry the lists of what blocks each export.
  // Fetch them while the export screen is open OR when Assistant changes hit 0 (so the hand-off card reflects real exportInfo).
  useEffect(() => {
    const needsExportInfo = showExportModal || (!hasOpenAssistantChanges && !redlinePreview);
    if (!needsExportInfo || !model || !snapshot) return;
    if (snapshot.exportInfoRevision === snapshot.docRevision) return;
    let current = true;
    const requestedDocId = model.docId;
    hubClient.getExportInfo(requestedDocId).then((info) => {
      if (!current) return;
      setSnapshot((previous) =>
        previous && previous.docId === requestedDocId && previous.docRevision === info.docRevision
          ? { ...previous, ...info }
          : previous,
      );
    }).catch(() => undefined);
    return () => { current = false; };
  }, [showExportModal, hasOpenAssistantChanges, redlinePreview, model?.docId, snapshot?.docRevision, snapshot?.exportInfoRevision]);

  // Stage 3 #1b: track whether focus currently sits inside Folio's .ProseMirror editor so InspectorPanel can show a calm shortcut hint.
  useEffect(() => {
    const syncFocus = () => {
      setEditorHasFocus(Boolean(document.activeElement?.closest?.('.ProseMirror')));
    };
    const onFocusIn = (e: FocusEvent) => {
      const target = e.target instanceof Element ? e.target : null;
      setEditorHasFocus(Boolean(target?.closest?.('.ProseMirror') || document.activeElement?.closest?.('.ProseMirror')));
    };
    const onFocusOut = () => {
      window.requestAnimationFrame(syncFocus);
    };
    syncFocus();
    document.addEventListener('focusin', onFocusIn, true);
    document.addEventListener('focusout', onFocusOut, true);
    window.addEventListener('blur', syncFocus);
    return () => {
      document.removeEventListener('focusin', onFocusIn, true);
      document.removeEventListener('focusout', onFocusOut, true);
      window.removeEventListener('blur', syncFocus);
    };
  }, []);
  const [externalChange, setExternalChange] = useState<ExternalChangeNotice | null>(null);
  const captureWindowBytesRef = useRef<() => Promise<Uint8Array | undefined>>(async () => undefined);
  const {
    showCompareModal, setShowCompareModal,
    compareLeft, setCompareLeft, compareRight, setCompareRight,
    compareLeftPolicy, setCompareLeftPolicy, compareRightPolicy, setCompareRightPolicy,
    compareOverwrite, setCompareOverwrite,
    isComparing, compareResult, compareError, diskCompare, diskCompareRef,
    resetCompareOutcome, dismissDiskCompare, handleOpenCompareModal, handleCompareWithDisk, handleRunCompare,
  } = useCompareFlow({ model, externalChange, setWorkspaceFiles, setSentFiles, setWorkspaceDir, refreshWorkspaceList, captureWindowBytesRef });
  const [isReloading, setIsReloading] = useState(false);
  const [isSavingCopy, setIsSavingCopy] = useState(false);
  const [busyAlias, setBusyAlias] = useState<string | null>(null);
  const [reloadNonce, setReloadNonce] = useState(0);
  // PR4: every document state (WebSocket `doc:state` and the HTTP answers of open/active/mutations) goes through one
  // gate keyed by the hub's stateSeq/hubEpoch, so the second copy of the same state (or a stale one) is not re-rendered.
  const docStateGateRef = useRef<DocStateGate | null>(null);
  if (docStateGateRef.current === null) docStateGateRef.current = createDocStateGate();
  const applyDocState = useCallback(
    (
      next: { model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport } & StateStamp,
      options?: { transition?: boolean },
    ): boolean => {
      const gate = docStateGateRef.current!;
      if (!gate.offer({ docId: next.model.docId, stateSeq: next.stateSeq, hubEpoch: next.hubEpoch })) return false;
      const apply = () => {
        setModel((prev) => {
          if (prev && prev.docId === next.model.docId && next.model.docRevision < prev.docRevision) {
            setReloadNonce((n) => n + 1);
          }
          return next.model;
        });
        setSnapshot(next.snapshot);
        setAudit(next.audit);
      };
      if (options?.transition) startTransition(apply);
      else apply();
      return true;
    },
    [],
  );
  // Warm the folio editor chunk while the lawyer is still looking at the file list / the first paint.
  useEffect(() => {
    if (connectionState !== 'connected' || !windowReady) return;
    const warm = () => { void import('./components/FolioDocumentView'); };
    const w = window as Window & { requestIdleCallback?: (cb: () => void) => number; cancelIdleCallback?: (id: number) => void };
    if (typeof w.requestIdleCallback === 'function') {
      const id = w.requestIdleCallback(warm);
      return () => w.cancelIdleCallback?.(id);
    }
    const id = window.setTimeout(warm, 200);
    return () => window.clearTimeout(id);
  }, [connectionState, windowReady]);

  // Notices live in an external store: notify() never re-renders App (only <NoticeHost/> subscribes).
  const notify = pushNotice;

  useEffect(() => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return;
    const mq = window.matchMedia('(prefers-color-scheme: dark)');
    const sync = () => setIsDarkTheme(isDarkThemeActive());
    mq.addEventListener('change', sync);
    return () => mq.removeEventListener('change', sync);
  }, []);

  const handleToggleTheme = useCallback(() => {
    const next = toggleThemePreference();
    setIsDarkTheme(next === 'dark');
  }, []);


  /**
   * QA P1-2: the hub (restarted, new hubEpoch) has no session of the document the window shows and the window holds
   * edits the hub lacks (or reopening failed): a red banner with a download of the window's version and a reopen.
   */
  const [hubSessionLost, setHubSessionLost] = useState<{ docId: string; reopenPath: string; mode: WorkMode; fileName: string; reason: string } | null>(null);
  const [isReopeningSession, setIsReopeningSession] = useState(false);
  /** QA P1-4: the reason the editor window's conflict strip shows; the notice banner never repeats it. */
  const [folioConflictReason, setFolioConflictReason] = useState<string | null>(null);

  /** QA P1-2: opens the shown file again in the hub (it restores the .asystent.docx checkpoint) and reloads the page. */
  const reopenLostSession = async (lost: { docId: string; reopenPath: string; mode: WorkMode; fileName: string }): Promise<boolean> => {
    setIsReopeningSession(true);
    try {
      const opened = await hubClient.openDocument(lost.reopenPath, lost.mode);
      if (shownDocId.current !== lost.docId) return false; // the lawyer switched documents meanwhile
      docStateGateRef.current?.reset();
      applyDocState(opened);
      setLogs(opened.logs ?? []);
      setExternalChange(opened.externalChange ?? null);
      setActiveChangeId(null);
      setHubSessionLost(null);
      setReloadNonce((n) => n + 1); // the page is installed again from the restored session
      notify(HUB_SESSION_RESTORED_MESSAGE);
      return true;
    } catch (err) {
      const message = err instanceof Error ? hubErrorText(err.message) || err.message : '';
      const hasWindowEdits = windowReady && (folioRef.current?.hasUnsavedWindowEdits() ?? false);
      setHubSessionLost({
        ...lost,
        reason: hubSessionReopenFailedMessage(lost.fileName, message, hasWindowEdits),
      });
      return false;
    } finally {
      setIsReopeningSession(false);
    }
  };

  /**
   * PR5 + QA P1-1/P1-2: after the WebSocket reconnects the window re-reads the shown document (a doc:state or
   * doc:revision emitted while it was down is lost). The page is brought to the hub's revision when it is behind. When
   * the hub no longer has the document open (it restarted on the same port), the window reopens it when it holds
   * nothing the hub lacks; otherwise it never overwrites the lawyer's work and shows what to do instead.
   */
  const handleHubReconnect = useStableHandler(async () => {
    const docId = shownDocId.current;
    if (!docId) return;
    let info: Awaited<ReturnType<typeof hubClient.getActiveSessionInfo>>;
    try {
      info = await hubClient.getActiveSessionInfo(docId);
    } catch {
      return;
    }
    if (shownDocId.current !== docId) return;
    const session = info.active;
    const knownEpoch = docStateGateRef.current?.peek()?.hubEpoch;
    const restarted = Boolean(info.hubEpoch && knownEpoch && info.hubEpoch !== knownEpoch);
    if (restarted || !session) {
      const freshBoot = await hubClient.refreshSessionInfo();
      if (shownDocId.current !== docId) return;
      if (freshBoot) {
        setDefaultAuthor(freshBoot.author || '');
        setAuthorConfigured(freshBoot.authorConfigured ?? Boolean(freshBoot.author?.trim()));
        if (freshBoot.hubPort) setHubPort(freshBoot.hubPort);
        if (freshBoot.mcpBinPath) setMcpBinPath(freshBoot.mcpBinPath);
      }
    }
    const view = windowReady ? folioRef.current : null;
    const hasWindowEdits = view?.hasUnsavedWindowEdits() ?? false;
    const shown = model && model.docId === docId ? model : null;
    const plan = planSessionRecovery({
      shownDocId: docId,
      active: session ? { docId: session.model.docId } : null,
      hasWindowEdits,
      canReopen: Boolean(shown?.originalPath),
    });
    if (plan === 'none' && session) {
      setHubSessionLost(null);
      if (applyDocState(session, { transition: true })) setLogs(session.logs ?? []);
      if (session.externalChange) setExternalChange(session.externalChange);
      if (restarted && !hasWindowEdits) {
        setReloadNonce((n) => n + 1); // another hub process: install its copy afresh
      } else if (view) {
        void view.syncToRevision(session.model.docRevision).catch((error: unknown) =>
          notify(error instanceof Error ? error.message : t('Nie udało się wczytać wersji z Hubu.'), 'error'));
      }
      return;
    }
    if (plan === 'none') return;
    const lost = {
      docId,
      reopenPath: shown ? reopenPathFor(shown.originalPath, workspaceDir) : '',
      mode: shown?.mode ?? 'review',
      fileName: shown?.fileName ?? docId,
    };
    if (plan === 'reopen') {
      await reopenLostSession(lost);
      return;
    }
    setHubSessionLost({ ...lost, reason: HUB_SESSION_LOST_MESSAGE });
  });

  const handleReopenLostSession = async () => {
    if (!hubSessionLost || isReopeningSession) return;
    const hasWindowEdits = (windowReady && folioRef.current?.hasUnsavedWindowEdits()) || false;
    if (hasWindowEdits && !window.confirm(
      t('Ponowne otwarcie wczyta dokument z sesji zapisanej przez Hub. Niezapisane poprawki z tego okna zostaną utracone. ')
      + t('Jeśli chcesz je zachować, anuluj i najpierw pobierz swoją wersję z okna (.docx). Otworzyć dokument ponownie?'),
    )) return;
    await reopenLostSession(hubSessionLost);
  };

  const handleDownloadWindowVersion = async () => {
    const bytes = windowReady ? await folioRef.current?.exportCurrentBytes() : null;
    if (!bytes) {
      notify(t('Okno nie ma wersji do pobrania (dokument nie jest otwarty w edytorze).'), 'error');
      return;
    }
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = 'moja-wersja-z-okna.docx';
    a.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
  };

  // Bootstrap secure Hub session + WebSocket live sync
  useEffect(() => {
    let active = true;

    const unsubscribeStatus = hubClient.subscribeStatus((connected) => {
      if (active) setWsConnected(connected);
    });
    const unsubscribeState = hubClient.subscribeState((state) => {
      if (active) setConnectionState(state);
    });

    const onHashChange = () => {
      if (/#.*token=/i.test(window.location.hash)) {
        window.location.reload();
      }
    };
    window.addEventListener('hashchange', onHashChange);

    const unsubscribeWs = hubClient.subscribeWs((event) => {
      if (!active) return;
      if (event.type === 'doc:state') {
        const p = event.payload as {
          model: DocumentModel;
          snapshot: DocumentSnapshot;
          audit: LegalAuditReport;
        };
        if (p?.model) {
          applyDocState({ ...p, stateSeq: event.stateSeq, hubEpoch: event.hubEpoch }, { transition: true });
        }
      } else if (event.type === 'doc:instructions') {
        const p = event.payload as { lawyerInstructions?: LawyerInstructionView[] } | null;
        if (p && Array.isArray(p.lawyerInstructions)) {
          setSnapshot((prev) =>
            prev && (!event.docId || prev.docId === event.docId)
              ? {
                  ...prev,
                  lawyerInstructions: p.lawyerInstructions!.length > 0 ? p.lawyerInstructions : undefined,
                }
              : prev,
          );
        }
      } else if (event.type === 'tasks:listeners') {
        const p = event.payload as { count?: unknown; t3Bound?: unknown; claudeHookConnected?: unknown } | null;
        if (p && typeof p.count === 'number' && Number.isFinite(p.count)) {
          setAssistantListenerCount(Math.max(0, Math.trunc(p.count)));
        }
        if (p && typeof p.t3Bound === 'boolean') {
          setT3ThreadBound(p.t3Bound);
        }
        if (p && typeof p.claudeHookConnected === 'boolean') {
          setClaudeHookConnected(p.claudeHookConnected);
        }
      } else if (event.type === 'audit:report') {
        setAudit(event.payload as LegalAuditReport);
      } else if (event.type === 'session:log') {
        const entry = event.payload as SessionLogEntry;
        setLogs((prev) => [entry, ...prev.filter((x) => x.id !== entry.id)]); // R4h: nothing is dropped; the list shows the newest and a control for the older ones
      } else if (event.type === 'doc:external_change') {
        const info = event.payload as ExternalChangeNotice | null;
        if (info?.message) setExternalChange(info);
      } else if (event.type === 'doc:opened') {
        const opened = event.payload as { docId?: string; fileName?: string; relativePath?: string } | null;
        if (opened?.docId && opened.relativePath) handleAgentOpenedDocument(opened.docId, opened.relativePath, opened.fileName ?? opened.relativePath);
      }
    });

    // PR5: a doc:state emitted while the WebSocket was down is lost; after a reconnect the window re-reads the active
    // document (the stateSeq gate drops it when nothing changed meanwhile).
    // QA P1-1/P1-2: the page is brought to the hub's revision too, and a hub that restarted without the session of
    // the shown document is recovered (or the lawyer is told plainly), see handleHubReconnect.
    const unsubscribeReconnect = hubClient.subscribeReconnect(() => {
      if (active) void handleHubReconnect();
    });

    (async () => {
      try {
        const boot = await hubClient.initSession();
        if (!active) return;
        setDefaultAuthor(boot.author || '');
        setAuthorConfigured(boot.authorConfigured ?? Boolean(boot.author?.trim()));
        if (boot.hubPort) setHubPort(boot.hubPort);
        if (boot.mcpBinPath) setMcpBinPath(boot.mcpBinPath);
        setDesktopBundle(Boolean(boot.desktopBundle));
        // PR5: the Folio window never reads model.blocks/comments, so it asks for slim models before the first one.
        hubClient.setSlimModel(true);
        setWindowReady(true);
        setWorkspaceDir(boot.workspaceDir);

        const [session, ws, listeners] = await Promise.all([
          hubClient.getActiveSession(readWindowDoc()),
          hubClient.listWorkspaceFiles(),
          hubClient.getTaskListeners(),
        ]);
        if (!active) return;
        setAssistantListenerCount(listeners.listenerCount);
        setT3ThreadBound(listeners.t3Bound);
        setClaudeHookConnected(listeners.claudeHookConnected);
        setWorkspaceFiles(ws.files);
        setRedlineFiles(ws.redlineFiles ?? []);

        if (session) {
          applyDocState(session);
          setLogs(session.logs ?? []);
          setExternalChange(session.externalChange ?? null);
        } else if (ws.files.length > 0) {
          try {
            const opened = await hubClient.openDocument(ws.files[0].relativePath, 'review');
            if (!active) return;
            applyDocState(opened);
            setLogs(opened.logs ?? []);
            setExternalChange(opened.externalChange ?? null);
          } catch (openErr) {
            if (active) {
              setEmptyWorkspaceError(
                openErr instanceof Error ? openErr.message : t('Nie udało się otworzyć dokumentu w katalogu roboczym.')
              );
            }
          }
        }
      } catch (err) {
        if (active) {
          setLoadError(
            err instanceof Error ? err.message : t('Nie udało się połączyć z lokalnym Hubem MCP.')
          );
        }
      } finally {
        if (active) setLoading(false);
      }
    })();

    return () => {
      active = false;
      window.removeEventListener('hashchange', onHashChange);
      unsubscribeStatus();
      unsubscribeState();
      unsubscribeWs();
      unsubscribeReconnect();
    };
  }, []);

  // Close open modals on Escape + global Agent-First shortcuts (⌘K, ⌘⌥R, ⌘\, ⌘S, ⌘⇧↵, /)
  const saveWorkingCopyRef = useRef<() => void>(() => undefined);
  const dispatchTasksRef = useRef<() => boolean>(() => false);
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        const hadAppModal =
          showExportModal ||
          showMcpModal ||
          showDocPicker ||
          showNewDocModal ||
          showCompareModal ||
          showCommandPalette ||
          Boolean(diskCompareRef.current);
        if (hadAppModal) {
          setShowExportModal(false);
          setShowMcpModal(false);
          setShowDocPicker(false);
          setShowNewDocModal(false);
          setShowCompareModal(false);
          setShowCommandPalette(false);
          if (diskCompareRef.current) dismissDiskCompare();
          return;
        }
        // Stage 3 #1b: when no modal/popover/find-dialog is open and focus sits in .ProseMirror,
        // Escape cleanly blurs the editor so the lawyer can immediately resume J/K/A/R review.
        // Note: ProseMirror's BaseKeymap binds Escape to selectParentNode (which calls preventDefault),
        // while open popovers/menus call stopPropagation() in capture phase and never reach this listener.
        const activeEl = document.activeElement instanceof HTMLElement ? document.activeElement : null;
        if (
          activeEl?.closest('.ProseMirror') &&
          !document.querySelector('[role="dialog"], [role="menu"], .docx-find-replace-dialog')
        ) {
          activeEl.blur();
          setEditorHasFocus(false);
        }
        return;
      }

      const mod = e.metaKey || e.ctrlKey;
      const lower = e.key.toLowerCase();

      // ⌘K / Ctrl+K: Command Palette
      if (mod && !e.altKey && lower === 'k') {
        e.preventDefault();
        setShowCommandPalette((open) => !open);
        return;
      }

      // ⌘S / Ctrl+S: Save working copy (prevent browser save dialog)
      if (mod && !e.altKey && !e.shiftKey && lower === 's') {
        e.preventDefault();
        if (!redlinePreview && !isSaving) {
          saveWorkingCopyRef.current();
        }
        return;
      }

      // ⌘⇧↵ / Ctrl+Shift+Enter: Dispatch open tasks to listening Assistant watcher
      if (mod && e.shiftKey && !e.altKey && e.key === 'Enter') {
        if (!document.querySelector('[role="dialog"], [aria-modal="true"]') && !redlinePreview && dispatchTasksRef.current()) {
          e.preventDefault();
        }
        return;
      }

      // ⌘\ / Ctrl+\: Toggle Document Outline (Konspekt)
      if (mod && !e.altKey && (e.key === '\\' || e.code === 'Backslash')) {
        if (!redlinePreview && windowReady) {
          e.preventDefault();
          setOutlineOpen((open) => !open);
        }
        return;
      }

      // ⌘⌥R / Ctrl+Alt+R: Toggle Formatting Toolbar (on macOS Option+R produces '®', so match e.code === 'KeyR' too)
      if (mod && e.altKey && (lower === 'r' || e.code === 'KeyR')) {
        if (!redlinePreview && windowReady) {
          e.preventDefault();
          setFormattingOpen((open) => !open);
        }
        return;
      }

      // `/`: Open & focus Inspector search/filter drawer (when outside text inputs and modals)
      if (
        !mod &&
        !e.altKey &&
        !e.isComposing &&
        e.key === '/' &&
        !redlinePreview &&
        !showExportModal &&
        !showCompareModal &&
        !showMcpModal &&
        !showDocPicker &&
        !showNewDocModal &&
        !showCommandPalette &&
        !isEditableTarget(e.target, document.activeElement)
      ) {
        e.preventDefault();
        setSidebarOpen(true);
        setInspectorTab('changes');
        setFilterFocusNonce((n) => n + 1);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [redlinePreview, isSaving, windowReady, showExportModal, showCompareModal, showMcpModal, showDocPicker, showNewDocModal, showCommandPalette]);

  /**
   * R3f item B / R3g: a committed document switch (another document, an upload, a reset). From the commit until the
   * end (flush the old document → open the new one → install it) the folio window is frozen: input into the old
   * document is refused and counted. The old document's pending edits are saved and the hub's answer is awaited; if
   * that fails the window stays and the reason is shown. Each switch gets a sequence number: the answer of a switch
   * that a newer one replaced is ignored, so it never replaces the document the lawyer works in.
   */
  const switchDocument = async <T,>(open: () => Promise<T>, apply: (out: T) => void) => {
    const seq = ++switchSeq.current;
    const view = windowReady ? folioRef.current : null;
    view?.freeze();
    let out: T;
    try {
      if (view && !(await view.leave())) {
        notify(LEAVE_REFUSED_MESSAGE, 'error');
        throw new Error(LEAVE_REFUSED_MESSAGE);
      }
      out = await open();
    } catch (error) {
      if (seq === switchSeq.current) view?.unfreeze(true); // the window stays: it reports what it refused
      throw error;
    }
    if (seq !== switchSeq.current) {
      // Abandoned: a newer switch owns the window. Its late open made another document the hub's active one; the
      // document the window shows becomes active again (MCP tools and a reload follow the window).
      if (shownDocId.current) void hubClient.getActiveSession(shownDocId.current).catch(() => undefined);
      return;
    }
    const refused = view?.unfreeze(false) ?? 0;
    if (refused > 0) setSwitchDropped((count) => count + refused);
    apply(out);
  };

  /**
   * The lawyer opened or created a document: they can type at once. With changes to review the keyboard stays with the
   * review (J/K/A/R), which works only outside the text. Never while another field or window has the focus.
   */
  const caretForDoc = useRef<string | null>(null);
  const readyDoc = useRef<string | null>(null);
  const placeCaret = useStableHandler(() => {
    if (!model || caretForDoc.current !== model.docId || readyDoc.current !== model.docId) return;
    // The window the document was chosen in is still closing: the effect below calls again.
    if (document.querySelector('[aria-modal="true"]')) return;
    caretForDoc.current = null;
    if ((snapshot?.trackedChanges.length ?? 0) > 0) return;
    if (document.activeElement?.matches('input, textarea, select, [contenteditable="true"]')) return;
    folioRef.current?.focusEditor();
  });
  const handleDocumentReady = useStableHandler((docId: string) => {
    readyDoc.current = docId;
    placeCaret();
  });
  // The windows people type into are loaded in advance: the first one opens before the next key press.
  useEffect(() => {
    if (!windowReady) return;
    void Promise.all([
      import('./components/CommandPaletteModal'), import('./components/NewDocumentModal'),
    ]).catch(() => undefined);
  }, [windowReady]);
  useEffect(() => {
    if (!showDocPicker && !showNewDocModal) placeCaret();
  }, [showDocPicker, showNewDocModal, placeCaret]);
  const wantCaret = (docId: string) => {
    caretForDoc.current = docId;
    // The same document again: its window is not loaded anew, so it does not report readiness.
    if (docId === model?.docId && !redlinePreview) window.setTimeout(placeCaret, 0);
  };

  // QA R4 round 3 + Hydrogen QA P1-1: the agent opened another document over MCP: the window follows it (saving the
  // lawyer's edits first, exactly like choosing a document in the list). Track in-flight target so rapid A→B→A
  // ping-pong does not drop the return to A while A→B is still flushing.
  const handleAgentOpenedDocument = useStableHandler((docId: string, relativePath: string, fileName: string) => {
    if (redlinePreview) return;
    if (model?.docId === docId && !pendingAgentSwitchDocId.current) return;
    if (pendingAgentSwitchDocId.current === docId) return;
    pendingAgentSwitchDocId.current = docId;
    void switchDocument(() => hubClient.openDocument(relativePath, 'review'), (opened) => {
      if (pendingAgentSwitchDocId.current === docId) pendingAgentSwitchDocId.current = null;
      setExternalChange(opened.externalChange ?? null);
      applyDocState(opened);
      setLogs(opened.logs ?? []);
      setActiveChangeId(null);
      notify(t`Asystent otworzył dokument: ${fileName}`);
    }).catch(() => {
      if (pendingAgentSwitchDocId.current === docId) pendingAgentSwitchDocId.current = null;
    });
  });

  const handleJumpToAnchor = useStableHandler((anchorId: string, changeId?: string, options?: { silent?: boolean }) => {
    if (windowReady && model) {
      const targetChange = changeId ? snapshot?.trackedChanges.find((c) => c.changeId === changeId) : undefined;
      const targetRevisionIds = targetChange?.revisionIds;
      if (changeId) setActiveChangeId(changeId);
      // Stage 3 #1a: if the body [data-revision-id] element is already mounted, scroll directly to it without touching ProseMirror focus.
      if (targetRevisionIds && targetRevisionIds.length > 0 && folioRef.current?.scrollToAnchor('', targetRevisionIds)) {
        return;
      }
      // Non-body story changes (headers, footers, footnotes) have no body anchorId — selecting the card is enough.
      if (!anchorId) return;
      // Fallback: scroll folio's window to the paragraph by its w14:paraId (UI: panel stays the place of decisions).
      void hubClient.paraIdMap(model.docId).then(({ paraIds }) => {
        const paraId = paraIds[anchorId];
        if (!paraId) {
          if (!options?.silent) {
            notify(t`Nie udało się przewinąć okna do akapitu ${anchorId} (brak identyfikatora akapitu w kopii roboczej).`, 'error');
          }
          return;
        }
        if (!folioRef.current?.scrollToAnchor(paraId, targetRevisionIds)) {
          if (options?.silent) {
            window.setTimeout(() => {
              folioRef.current?.scrollToAnchor(paraId, targetRevisionIds);
            }, 150);
          } else {
            notify(t`Nie udało się przewinąć okna do akapitu ${anchorId} (brak identyfikatora akapitu w kopii roboczej).`, 'error');
          }
        }
      }).catch((err: unknown) => {
        if (!options?.silent) {
          notify(err instanceof Error ? err.message : t('Nie udało się przewinąć okna.'), 'error');
        }
      });
      return;
    }
    if (changeId) {
      setActiveChangeId(changeId);
    }
  });

  const handleChangeMode = useStableHandler(async (nextMode: WorkMode) => {
    if (!model || model.mode === nextMode) return;
    try {
      if (!(await flushWindow())) {
        notify(FLUSH_REFUSED_MESSAGE(t('Nie zmieniono trybu pracy')), 'error');
        return;
      }
      await hubClient.setWorkMode(model.docId, nextMode);
      if (nextMode === 'draft') {
        setFormattingOpen(true);
      }
      notify(
        nextMode === 'review'
          ? t('Przełączono na tryb Recenzja umowy (Track Changes).')
          : t('Przełączono na tryb Własny projekt.')
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Błąd zmiany trybu.'), 'error');
    }
  });

  /** R3h item 2: an action that reads the hub's copy first saves the window's edits and waits for the hub. */
  const flushWindow = async () => !windowReady || !folioRef.current || folioRef.current.leave();

  // R3h item 4: the document the window shows is remembered for this tab (a reload reopens it).
  const currentDocId = model?.docId ?? null;
  useEffect(() => {
    shownDocId.current = currentDocId;
    setHubSessionLost((lost) => (lost && lost.docId !== currentDocId ? null : lost));
    setHasCurrentSelection(false);
    deletedTaskUndoStackRef.current = [];
    deleteUndoNoticeIdRef.current = null;
    if (!currentDocId) return;
    try {
      window.sessionStorage.setItem(WINDOW_DOC_KEY, currentDocId);
    } catch {
      // storage unavailable: a reload opens the hub's active document
    }
  }, [currentDocId]);

  // R3h item 5: until the window's own choke point listens, the lawyer's input is counted here.
  useEffect(() => {
    if (inputGuarded && windowReady) return;
    if (!loading && !windowReady) return;
    let count = 0;
    let keyCounted = false;
    const onInput = (event: Event) => {
      if (!event.isTrusted) return;
      const target = event.target instanceof Element ? event.target : null;
      if (target?.closest?.('input, textarea, [contenteditable="true"]')) return;
      const key = event instanceof KeyboardEvent ? event.key : '';
      if (event.type === 'keyup') { keyCounted = false; return; }
      let edit = false;
      if (event.type === 'keydown') {
        const copy = event instanceof KeyboardEvent && (event.metaKey || event.ctrlKey);
        edit = !copy && !(event as KeyboardEvent).isComposing && (key.length === 1 || key === 'Enter' || key === 'Backspace' || key === 'Delete' || key === 'Tab');
        keyCounted = edit;
      } else if (event.type === 'beforeinput') {
        edit = !keyCounted && !(event as InputEvent).isComposing;
      } else if (event.type === 'compositionend') {
        edit = !!(event as CompositionEvent).data;
      } else {
        edit = true; // paste, drop
      }
      if (edit) count += 1;
    };
    const types = ['keydown', 'keyup', 'beforeinput', 'compositionend', 'paste', 'drop'] as const;
    for (const type of types) document.addEventListener(type, onInput, true);
    return () => {
      for (const type of types) document.removeEventListener(type, onInput, true);
      if (count > 0) setConnectingDropped((previous) => previous + count);
    };
  }, [loading, windowReady, inputGuarded]);

  const handleSaveWorkingCopy = useStableHandler(async () => {
    if (!model) return;
    setIsSaving(true);
    try {
      if (!(await flushWindow())) {
        notify(FLUSH_REFUSED_MESSAGE(t('Nie zapisano kopii')), 'error');
        return;
      }
      const { result } = await hubClient.callMcpTool<{ workingFileName?: string; status?: string; reason?: string }>(
        'save_working_copy',
        { docId: model.docId }
      );
      if (result.status === 'rejected') {
        notify(result.reason || t('Nie udało się zapisać kopii roboczej.'), 'error');
        return;
      }
      notify(t`Zapisano kopię roboczą: ${result.workingFileName}`);
      await refreshWorkspaceList();
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się zapisać kopii roboczej.'), 'error');
    } finally {
      setIsSaving(false);
    }
  });
  saveWorkingCopyRef.current = () => {
    void handleSaveWorkingCopy();
  };

  const handleReplyComment = async (commentId: string, body: string): Promise<boolean> => {
    if (!model) return false;
    const { result } = await hubClient.applyLawyerProposal<{ status: string; reason?: string }>(
      model.docId,
      'propose_comment',
      {
        anchorId: '',
        quote: '',
        body,
        replyToCommentId: commentId,
      }
    );
    if (result.status === 'rejected') {
      notify(result.reason || t('Nie udało się dodać odpowiedzi.'), 'error');
      return false;
    }
    notify(t('Dodano odpowiedź w wątku komentarza.'));
    return true;
  };

  const handleResolveComment = useStableHandler(async (commentId: string, resolved: boolean) => {
    if (!model) return;
    // QA R4 (real contracts): a refusal (e.g. another author's thread, which TropWord does not change) is said, never silent.
    try {
      const out = await hubClient.resolveComment(model.docId, commentId, resolved);
      applyDocState(out);
      notify(resolved ? t('Oznaczono wątek jako rozwiązany.') : t('Przywrócono wątek do otwartych.'));
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się zmienić stanu wątku.'), 'error');
    }
  });

  // R4g D9: the whole thread of the assistant goes after the lawyer confirms the numbers the hub counted in the file.
  // R4h: the window saves first (the hub reads and reopens its own copy), and the numbers come from the hub, not from the panel.
  const handleDeleteAssistantThread = useStableHandler(async (comment: CommentThread) => {
    if (!model) return;
    if (!(await flushWindow())) {
      notify(FLUSH_REFUSED_MESSAGE(t('Nie usunięto wątku')), 'error');
      return;
    }
    const key = comment.stableId ?? comment.id;
    try {
      let numbers = '';
      try {
        await hubClient.deleteAssistantCommentThread(model.docId, key, false);
      } catch (err) {
        numbers = err instanceof Error ? err.message : '';
      }
      if (!/Potwierdź usunięcie/.test(numbers)) throw new Error(numbers || t('Nie udało się usunąć wątku komentarzy.'));
      if (!window.confirm(t`${tm(numbers.replace(' Potwierdź usunięcie.', '').replace(/\.$/, ''))}. Usunąć cały wątek? Tej operacji nie można cofnąć.`)) return;
      const out = await hubClient.deleteAssistantCommentThread(model.docId, key, true);
      applyDocState(out);
      setLogs(out.logs ?? []);
      notify(t('Usunięto wątek komentarzy Asystenta.'));
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się usunąć wątku komentarzy.'), 'error');
    }
  });

  // R4g B5: a comment of the lawyer marked internal stays out of the exports for the other side.
  const handleSetCommentInternal = useStableHandler(async (commentId: string, internal: boolean) => {
    if (!model) return;
    if (!(await flushWindow())) {
      notify(FLUSH_REFUSED_MESSAGE(t('Nie oznaczono komentarza')), 'error');
      return;
    }
    try {
      const out = await hubClient.setCommentInternal(model.docId, commentId, internal);
      applyDocState(out);
      setLogs(out.logs ?? []);
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się oznaczyć komentarza.'), 'error');
    }
  });

  // R-WC5 (G4): lawyer explicitly confirms (or revokes) an author alias as their own for this document.
  const handleSetAuthorAlias = useStableHandler(async (alias: string, treatAsOwn: boolean) => {
    if (!model) return;
    setBusyAlias(alias);
    try {
      if (!(await flushWindow())) {
        notify(FLUSH_REFUSED_MESSAGE(t('Nie zapisano decyzji o aliasie autora')), 'error');
        return;
      }
      const out = await hubClient.setAuthorAlias(model.docId, alias, treatAsOwn);
      applyDocState(out);
      setLogs(out.logs ?? []);
      notify(
        treatAsOwn
          ? t`Potwierdzono alias „${alias}” jako własnego autora („${defaultAuthor}”) w tym dokumencie.`
          : t`Cofnięto potwierdzenie aliasu „${alias}” jako własnego autora w tym dokumencie.`,
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się zapisać decyzji o aliasie autora.'), 'error');
      throw err;
    } finally {
      setBusyAlias(null);
    }
  });

  /**
   * `silent` (QA P2): the caller (the bulk "accept all Assistant changes") shows one notice for the whole batch, so the
   * single-change notice is not shown for every item. Returns whether the change was applied and the hub's message.
   */
  const acceptChange = useStableHandler(async (changeId: string, options?: { skipAutoAdvance?: boolean; silent?: boolean }): Promise<{ applied: boolean; message: string }> => {
    if (!model) return { applied: false, message: t('Brak aktywnego dokumentu.') };
    const beforeVisible = reviewFlow.beginChangeDecision(changeId);
    // QA R4 P0: an own-side change (Asystent, the lawyer, a confirmed alias) is approved, not merged into the text, so the
    // other side still sees it as a tracked change in `.klient.docx`; another author's change is accepted as in Word.
    const target = snapshot?.trackedChanges.find((change) => change.changeId === changeId);
    const ownSide = new Set(['Asystent', defaultAuthor || 'Prawnik', ...(snapshot?.confirmedAuthorAliases ?? [])]);
    const approve = Boolean(target && ownSide.has(target.author));
    if (approve && target?.approved) {
      reviewFlow.cancelPendingDecision();
      if (!options?.silent) notify(t('Ta zmiana jest już przyjęta: w wersji dla klienta będzie widoczna jako Twoja zmiana śledzona.'));
      return { applied: true, message: '' };
    }
    try {
      const out = await hubClient.resolveChange(model.docId, changeId, approve ? 'approve' : 'accept');
      applyDocState(out);
      reviewFlow.afterChangeDecision(changeId, out.result.status, beforeVisible, out.snapshot.trackedChanges, options);
      const applied = out.result.status === 'applied';
      if (options?.silent) return { applied, message: out.decisionMessage };
      notify(
        out.result.status === 'applied'
          ? approve ? out.decisionMessage : withKeptCommentNote(t('Przyjęto zmianę. Decyzja została zapisana w historii dokumentu.'), out.retainedCommentsNote)
          : out.decisionMessage,
        out.result.status === 'applied' ? 'info' : 'error',
      );
      return { applied, message: out.decisionMessage };
    } catch (err) {
      reviewFlow.cancelPendingDecision();
      throw err;
    }
  });

  const handleAcceptChange = useStableHandler(async (changeId: string, options?: { skipAutoAdvance?: boolean }): Promise<void> => {
    await acceptChange(changeId, options);
  });

  const handleRejectChange = useStableHandler(async (changeId: string, options?: { skipAutoAdvance?: boolean }): Promise<void> => {
    if (!model) return;
    const beforeVisible = reviewFlow.beginChangeDecision(changeId);
    try {
      const out = await hubClient.resolveChange(model.docId, changeId, 'reject');
      applyDocState(out);
      reviewFlow.afterChangeDecision(changeId, out.result.status, beforeVisible, out.snapshot.trackedChanges, options);
      notify(
        out.result.status === 'applied'
          ? withKeptCommentNote(t('Odrzucono zmianę. Decyzja została zapisana w historii dokumentu.'), out.retainedCommentsNote)
          : out.decisionMessage,
        out.result.status === 'applied' ? 'info' : 'error',
      );
    } catch (err) {
      reviewFlow.cancelPendingDecision();
      throw err;
    }
  });

  const reviewOwnAuthors = useMemo(
    () =>
      new Set([
        'Asystent',
        ...(defaultAuthor ? [defaultAuthor] : []),
        ...(snapshot?.confirmedAuthorAliases ?? []),
      ]),
    [defaultAuthor, snapshot?.confirmedAuthorAliases],
  );

  const reviewFlow = useReviewFlow({
    docId: model?.docId ?? null,
    trackedChanges: snapshot?.trackedChanges ?? [],
    comments: snapshot?.comments ?? [],
    ownAuthors: reviewOwnAuthors,
    activeChangeId,
    setActiveChangeId,
    sidebarOpen,
    inspectorTab,
    otherModalOpen: showExportModal || showCompareModal || showMcpModal || showDocPicker || showNewDocModal || showCommandPalette || redlinePreview !== null,
    isAcceptingAllAi,
    onJumpToAnchor: handleJumpToAnchor,
    onAcceptChange: handleAcceptChange,
    onRejectChange: handleRejectChange,
    onNotify: notify,
  });

  // Stage 3 #1a: numeric revision IDs of the currently selected body tracked change card (for canvas outline).
  const activeRevisionIdsRaw = useMemo(() => {
    if (!activeChangeId || !snapshot) return undefined;
    const active = snapshot.trackedChanges.find((c) => c.changeId === activeChangeId);
    if (!active) return undefined;
    if (active.revisionIds && active.revisionIds.length > 0) return active.revisionIds;
    if (!active.partName || active.partName === 'word/document.xml') {
      const match = /^chg_(\d+)$/.exec(active.changeId);
      if (match) return [Number(match[1])];
    }
    return undefined;
  }, [activeChangeId, snapshot]);
  const activeRevisionIdsRef = useRef<number[] | undefined>(undefined);
  const activeRevisionIds = useMemo(() => {
    const prev = activeRevisionIdsRef.current;
    const next = activeRevisionIdsRaw;
    if (prev && next && prev.length === next.length && prev.every((v, i) => v === next[i])) return prev;
    activeRevisionIdsRef.current = next;
    return next;
  }, [activeRevisionIdsRaw]);

  // Stage 3 #1b: clicking a tracked change inside the A4 page selects its matching card in InspectorPanel.
  const reviewScope = reviewFlow.inspectorProps.reviewScope;
  const onChangeReviewScope = reviewFlow.inspectorProps.onChangeReviewScope;
  const handleSelectRevisionFromPage = useStableHandler((revId: number) => {
    if (!snapshot) return;
    const matched = snapshot.trackedChanges.find(
      (c) => c.revisionIds?.includes(revId) || c.changeId === `chg_${revId}`,
    );
    if (!matched) return;
    setActiveChangeId(matched.changeId);
    if (sidebarOpenRef.current) {
      setInspectorTab('changes');
    }
    if ((matched.author !== 'Asystent' || matched.approved) && reviewScope === 'assistant') {
      onChangeReviewScope('all');
    }
  });

  // Stage 3 #3: real export readiness summary passed to InspectorPanel's calm hand-off card.
  const handoffExportInfo = useMemo(
    () =>
      snapshot
        ? {
            ready: snapshot.exportInfoRevision === snapshot.docRevision,
            clientExportBlockers: snapshot.clientExportBlockers,
            cleanExportBlockers: snapshot.cleanExportBlockers,
            openVerificationFlags: audit?.summary.openVerificationFlags ?? 0,
            hiddenText: snapshot.hiddenText,
            missingFonts: snapshot.missingFonts,
          }
        : undefined,
    [snapshot, audit?.summary.openVerificationFlags],
  );

  // The only caller is the export window, which shows an error thrown here inside itself (a toast would stand behind the
  // window): a bulk decision that left changes unresolved reports why, in the dialog, after the document state is applied.
  const handleAcceptAllByAuthor = async (author: string) => {
    if (!model) return;
    const out = await hubClient.acceptAllChanges(model.docId, author);
    applyDocState(out);
    setActiveChangeId(null);
    if (out.unresolved.length > 0 || (out.listedCount > 0 && out.acceptedCount === 0)) throw new Error(out.decisionMessage);
    notify(out.decisionMessage, 'info');
  };

  const handleRejectAllByAuthor = async (author: string) => {
    if (!model) return;
    const out = await hubClient.rejectAllChanges(model.docId, author);
    applyDocState(out);
    setActiveChangeId(null);
    if (out.unresolved.length > 0 || (out.listedCount > 0 && out.rejectedCount === 0)) throw new Error(out.decisionMessage);
    notify(out.decisionMessage, 'info');
  };

  const handleAcceptAllAi = useStableHandler(async (changeIds: string[]) => {
    if (isAcceptingAllAi || changeIds.length === 0) return;
    setIsAcceptingAllAi(true);
    // QA P2: one correctly inflected notice for the batch; a change that was not applied stops the batch and its own
    // error notice (the hub's reason) stays visible, together with how many were accepted before it.
    const batch = changeIds.length > 1;
    let accepted = 0;
    try {
      if (!batch) {
        await acceptChange(changeIds[0], { skipAutoAdvance: true, silent: false });
        return;
      }
      if (!model) {
        notify(t('Nie przyjęto kolejnej zmiany, więc pozostałe czekają na decyzję: Brak aktywnego dokumentu.'), 'error');
        return;
      }
      const out = await hubClient.approveChanges(model.docId, changeIds);
      accepted = out.approvedCount;
      applyDocState(out);
      if (activeChangeId && out.approvedChangeIds.includes(activeChangeId)) {
        reviewFlow.afterChangeDecision(activeChangeId, 'applied', [], out.snapshot.trackedChanges, { skipAutoAdvance: true });
      }
      if (out.stoppedAt) {
        const done = accepted > 0 ? t`Przyjęto ${countText(accepted, 'zmianę', 'zmiany', 'zmian')} z ${changeIds.length}. ` : '';
        notify(t`${done}Nie przyjęto kolejnej zmiany, więc pozostałe czekają na decyzję: ${tm(out.stoppedAt.reason)}`, 'error');
        return;
      }
      if (batch) notify(ACCEPTED_MANY_MESSAGE(accepted));
    } catch (err) {
      const reason = err instanceof Error ? err.message : t('Nie udało się przyjąć zmian Asystenta.');
      notify(batch && accepted > 0 ? t`Przyjęto ${countText(accepted, 'zmianę', 'zmiany', 'zmian')} z ${changeIds.length}, potem wystąpił błąd: ${tm(reason)}` : reason, 'error');
    } finally {
      setIsAcceptingAllAi(false);
    }
  });

  const handleRunAudit = useStableHandler(async (options?: { includeOrphanSpaces?: boolean }) => {
    if (!model) return;
    setIsAuditing(true);
    try {
      const { result } = await hubClient.callMcpTool<LegalAuditReport>('run_legal_audit', {
        docId: model.docId,
        checks: ['definitions', 'cross_refs', 'citations', 'pre_send'],
        ...(options?.includeOrphanSpaces ? { includeOrphanSpaces: true } : {}),
      });
      setAudit(result);
      notify(
        t`Audyt zakończony: ${result.summary.total} uwag (definicje: ${result.summary.definitions}, odesłania: ${result.summary.crossRefs}, cytowania: ${result.summary.citations}, przed wysłaniem: ${result.summary.preSend ?? 0}).`
      );
    } finally {
      setIsAuditing(false);
    }
  });

  const handleExecuteMcpTool = async (tool: string, args: Record<string, unknown>) => {
    const { result } = await hubClient.callMcpTool(tool, args);
    const resObj = result as { status?: string; reason?: string; anchorId?: string } | null;
    if (resObj?.status === 'rejected') {
      notify(resObj.reason || t`Narzędzie ${tool} odrzuciło operację.`, 'error');
    } else if (resObj?.anchorId) {
      handleJumpToAnchor(resObj.anchorId);
      notify(t`MCP ${tool} zastosowano w ${resObj.anchorId}.`);
    }
    return result;
  };

  /**
   * QA P1-3: the hub cannot know what the lawyer typed in the editor window and has not been saved yet (e.g. a save
   * blocked by the external change), so the window asks about it itself, before the hub is called: reloading drops it,
   * whether or not the hub also asks about Assistant changes (409).
   */
  const handleReloadFromDisk = async (confirm = false, windowEditsConfirmed = false) => {
    if (!model || isReloading) return;
    const windowEdits = windowReady && !redlinePreview && (folioRef.current?.hasUnsavedWindowEdits() ?? false);
    if (windowEdits && !windowEditsConfirmed) {
      if (!window.confirm(reloadFromDiskQuestion(true, null))) return;
      windowEditsConfirmed = true;
    }
    setIsReloading(true);
    try {
      const reloaded = await hubClient.reloadDocument(model.docId, confirm);
      setExternalChange(null);
      setShowExportModal(false);
      applyDocState(reloaded);
      setLogs(reloaded.logs ?? []);
      setActiveChangeId(null);
      setReloadNonce((n) => n + 1);
      notify(t`Przeładowano z dysku: ${reloaded.reloadedFrom ?? reloaded.model.fileName}`);
    } catch (err) {
      const code = (err as { code?: string })?.code;
      if (!confirm && code === 'reload_confirmation_required') {
        const msg = err instanceof Error ? err.message : t('Sesja ma niezapisane zmiany Asystenta.');
        if (window.confirm(reloadFromDiskQuestion(windowEdits && !windowEditsConfirmed, msg))) {
          setIsReloading(false);
          await handleReloadFromDisk(true, windowEditsConfirmed);
          return;
        }
        return;
      }
      notify(err instanceof Error ? err.message : t('Nie udało się przeładować pliku z dysku.'), 'error');
    } finally {
      setIsReloading(false);
    }
  };

  const handleExportForClient = async (mode: ExportMode, lawyerAuthor: string, options?: ExportOptions) => {
    if (!model) throw new Error(t('Brak aktywnego dokumentu.'));
    if (!(await flushWindow())) throw new Error(FLUSH_REFUSED_MESSAGE(t('Nie wyeksportowano dokumentu')));
    const out = await hubClient.exportForClient(model.docId, mode, lawyerAuthor, options);
    const trimmed = lawyerAuthor.trim();
    if (!authorConfigured && trimmed) {
      setDefaultAuthor(trimmed);
      setAuthorConfigured(true);
    }
    return out;
  };

  const handleExportPdf = async (lawyerAuthor: string, options?: ExportPdfOptions) => {
    if (!model) throw new Error(t('Brak aktywnego dokumentu.'));
    if (!(await flushWindow())) throw new Error(FLUSH_REFUSED_MESSAGE(t('Nie zapisano pliku PDF')));
    const out = await hubClient.exportPdf(model.docId, lawyerAuthor, options);
    const trimmed = lawyerAuthor.trim();
    if (out.ok && !authorConfigured && trimmed) {
      setDefaultAuthor(trimmed);
      setAuthorConfigured(true);
    }
    return out;
  };

  const captureWindowBytes = async (): Promise<Uint8Array | undefined> => {
    if (!windowReady || !folioRef.current) return undefined;
    try {
      const bytes = await folioRef.current.exportCurrentBytes();
      if (bytes && bytes.byteLength > 0) return bytes;
    } catch {
      // fall through to explicit warning below
    }
    notify(t('Uwaga: nie udało się odczytać bieżącej treści okna edytora — użyto ostatniego stanu zapisanego w Hubie.'), 'error');
    return undefined;
  };

  const handleSaveSessionAsCopy = async () => {
    if (!model || isSavingCopy) return;
    setIsSavingCopy(true);
    try {
      await folioRef.current?.cancelPendingAutosave();
      const windowBytes = await captureWindowBytes();
      const saved = await hubClient.saveSessionAsCopy(model.docId, windowBytes);
      await folioRef.current?.cancelPendingAutosave();
      if (saved.logs) setLogs(saved.logs);
      setExternalChange(null);
      notify(t`Zapisano kopię sesji: ${saved.fileName}. Aby dalej zapisywać ten dokument, przeładuj z dysku lub otwórz zapisaną kopię.`);
      await refreshWorkspaceList();
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się zapisać kopii sesji.'), 'error');
    } finally {
      setIsSavingCopy(false);
    }
  };

  captureWindowBytesRef.current = captureWindowBytes;

  const handleInputGuard = useCallback(() => setInputGuarded(true), []);
  const handleOpenExportModal = openExportModal;
  // The window opens at once with the known files (a name typed right after the click goes to its search field); the
  // fresh list follows.
  const handleOpenDocPicker = useStableHandler(async () => {
    setShowDocPicker(true);
    await refreshWorkspaceList();
  });
  const handleToggleOutline = useCallback(() => setOutlineOpen((v) => !v), []);
  const handleToggleFormatting = useCallback(() => setFormattingOpen((v) => !v), []);
  const handleOpenMcpModal = openMcpModal;
  const handleOpenCompareModalClick = useStableHandler(() => {
    dismissNoticeIf((notice) => notice.kind === 'info');
    void handleOpenCompareModal();
  });
  const handleOpenCommandPalette = openCommandPalette;
  const handleToggleSidebar = useCallback(() => {
    autoCollapsedSidebarForCommentsRef.current = false;
    setSidebarOpen((v) => !v);
  }, []);

  const handleChangeShareSelection = useCallback((enabled: boolean) => {
    setShareSelectionWithAssistant(enabled);
    try {
      window.localStorage.setItem(SHARE_SELECTION_KEY, enabled ? 'true' : 'false');
    } catch {
      // Storage unavailable
    }
  }, []);

  const handleToggleAutoSendTasks = useCallback((enabled: boolean) => {
    setAutoSendTasks(enabled);
    try {
      window.localStorage.setItem(AUTO_SEND_TASKS_KEY, enabled ? 'true' : 'false');
    } catch {
      // Storage unavailable
    }
  }, []);

  const copyPlainText = async (text: string): Promise<boolean> => {
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(text);
        return true;
      }
    } catch {
      // Fall through to execCommand fallback
    }
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      ta.remove();
      return ok;
    } catch {
      return false;
    }
  };

  const resolveSelectionLocationLabel = (selection: CapturedBodySelection): string => {
    const firstStable = selection.stableIds[0];
    const matched = firstStable ? snapshot?.anchors.find((a) => a.stableId === firstStable) : undefined;
    if (matched?.locationLabel) return matched.locationLabel;
    return selection.kind === 'range' ? t('Zaznaczony fragment') : t('Bieżący akapit');
  };

  /** After a task the caret goes back to its place in the document, unless the lawyer is already somewhere else. */
  const returnToDocument = useCallback(() => {
    window.requestAnimationFrame(() => {
      if (focusIsFree()) folioRef.current?.focusEditor({ collapse: true });
    });
  }, []);

  const handleRequestAssignTask = useStableHandler((selection: CapturedBodySelection) => {
    if (redlinePreview || !model) return;
    const nextTarget: TaskComposerTarget = {
      stableIds: selection.stableIds,
      quote: selection.quote,
      ...(selection.prefix ? { prefix: selection.prefix } : {}),
      ...(selection.suffix ? { suffix: selection.suffix } : {}),
      locationLabel: resolveSelectionLocationLabel(selection),
    };
    const sameTarget =
      composerTarget !== null &&
      composerTarget.stableIds.join(',') === nextTarget.stableIds.join(',') &&
      composerTarget.quote === nextTarget.quote &&
      (composerTarget.prefix ?? '') === (nextTarget.prefix ?? '') &&
      (composerTarget.suffix ?? '') === (nextTarget.suffix ?? '');
    if (composerTarget && !sameTarget && composerDrafts.get(model.docId)?.trim()) {
      notify(t('Zachowano wpisany tekst — zadanie dotyczy teraz nowego zaznaczenia.'));
    }
    setSidebarOpen(true);
    setInspectorTab('changes');
    setComposerTarget(model.docId, nextTarget);
  });

  const handleCopySelectionReference = useStableHandler((selection: CapturedBodySelection) => {
    const label = resolveSelectionLocationLabel(selection);
    const md = formatSelectionReference(label, selection.stableIds, selection.quote);
    void copyPlainText(md).then((ok) => {
      if (ok) notify(t('Skopiowano odnośnik fragmentu dla Asystenta.'));
      else notify(t('Nie udało się skopiować odnośnika do schowka.'), 'error');
    });
  });

  const applyInstructionsList = useCallback((docId: string, list: LawyerInstructionView[], nextLogs?: SessionLogEntry[]) => {
    setSnapshot((prev) =>
      prev && prev.docId === docId
        ? { ...prev, lawyerInstructions: list.length > 0 ? list : undefined }
        : prev,
    );
    if (nextLogs) setLogs(nextLogs);
  }, []);

  const handleCreateTask = useStableHandler(
    async (
      instruction: string,
      target: TaskComposerTarget,
      options?: { sendNow?: boolean },
    ): Promise<boolean> => {
      if (!model) return false;
      try {
        const out = await hubClient.createLawyerInstruction(model.docId, {
          instruction,
          anchor: {
            stableIds: target.stableIds,
            quote: target.quote,
            ...(target.prefix ? { prefix: target.prefix } : {}),
            ...(target.suffix ? { suffix: target.suffix } : {}),
          },
        });
        applyInstructionsList(model.docId, out.lawyerInstructions, out.logs);
        composerDrafts.delete(model.docId);
        setComposerTarget(model.docId, null);
        returnToDocument();
        if ((options?.sendNow || autoSendTasks) && assistantListenerCount > 0) {
          try {
            const sent = await hubClient.dispatchLawyerInstructions(
              model.docId,
              options?.sendNow ? 'manual' : 'auto',
              [out.task.id],
            );
            if (sent.logs) setLogs(sent.logs);
            if (sent.deliveryError) {
              notify(
                t`Dodano zadanie #${out.task.seq}, ale nie udało się wybudzić T3 Code: ${sent.deliveryError}`,
                'error',
              );
            } else {
              notify(
                sent.deliveredCount > 0
                  ? t`Wysłano zadanie #${out.task.seq} do Asystenta.`
                  : t`Dodano zadanie dla Asystenta #${out.task.seq}.`,
              );
            }
            return true;
          } catch {
            // Fall back to standard created toast if dispatch failed.
          }
        }
        notify(t`Dodano zadanie dla Asystenta #${out.task.seq}.`);
        return true;
      } catch (err) {
        notify(err instanceof Error ? err.message : t('Nie udało się dodać zadania dla Asystenta.'), 'error');
        return false;
      }
    },
  );

  const handleUpdateTask = useStableHandler(
    async (id: string, patch: { instruction?: string; done?: boolean; expectedUpdatedAt?: string }): Promise<boolean> => {
      if (!model) return false;
      try {
        const out = await hubClient.updateLawyerInstruction(model.docId, id, patch);
        applyInstructionsList(model.docId, out.lawyerInstructions, out.logs);
        return true;
      } catch (err) {
        notify(err instanceof Error ? err.message : t('Nie udało się zaktualizować zadania dla Asystenta.'), 'error');
        return false;
      }
    },
  );

  const handleRepinTask = useStableHandler(async (task: LawyerInstructionView): Promise<boolean> => {
    if (!model) return false;
    const sel = folioRef.current?.captureSelection() ?? null;
    if (!sel) {
      notify(t('Zaznacz najpierw akapit lub fragment w dokumencie, aby przypiąć zadanie.'), 'error');
      return false;
    }
    try {
      const out = await hubClient.updateLawyerInstruction(model.docId, task.id, {
        anchor: {
          stableIds: sel.stableIds,
          quote: sel.quote,
          ...(sel.prefix ? { prefix: sel.prefix } : {}),
          ...(sel.suffix ? { suffix: sel.suffix } : {}),
        },
        expectedUpdatedAt: task.updatedAt,
      });
      applyInstructionsList(model.docId, out.lawyerInstructions, out.logs);
      notify(t`Przypięto ponownie zadanie #${task.seq}.`);
      return true;
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się przypiąć zadania.'), 'error');
      return false;
    }
  });

  const showDeleteUndoNotice = useStableHandler((docId: string, restoredSeq?: number) => {
    const stack = deletedTaskUndoStackRef.current.filter((entry) => entry.docId === docId);
    deletedTaskUndoStackRef.current = stack;
    if (stack.length === 0) {
      deleteUndoNoticeIdRef.current = null;
      if (restoredSeq !== undefined) {
        notify(t`Przywrócono zadanie #${restoredSeq}.`);
      }
      return;
    }
    const latest = stack[stack.length - 1];
    const seqList = stack.map((entry) => `#${entry.seq}`).join(', ');
    const message =
      restoredSeq !== undefined
        ? t`Przywrócono zadanie #${restoredSeq}. Nadal możesz cofnąć: ${seqList}.`
        : stack.length === 1
          ? t`Usunięto zadanie #${latest.seq}.`
          : t`Usunięto ${countText(stack.length, 'zadanie', 'zadania', 'zadań')} (${seqList}).`;
    deleteUndoNoticeIdRef.current = pushNotice(message, 'info', {
      label: t('Cofnij'),
      onClick: () => {
        const currentStack = deletedTaskUndoStackRef.current.filter((entry) => entry.docId === docId);
        const popped = currentStack.pop();
        deletedTaskUndoStackRef.current = currentStack;
        if (!popped) return;
        void hubClient
          .restoreLawyerInstruction(docId, popped.taskId)
          .then((restored) => {
            applyInstructionsList(docId, restored.lawyerInstructions, restored.logs);
            showDeleteUndoNotice(docId, popped.seq);
          })
          .catch(() => {
            deletedTaskUndoStackRef.current = [];
            deleteUndoNoticeIdRef.current = null;
            notify(t('Nie udało się przywrócić usuniętego zadania.'), 'error');
          });
      },
    });
  });

  const handleDeleteTask = useStableHandler(async (task: LawyerInstructionView): Promise<void> => {
    if (!model) return;
    const docId = model.docId;
    try {
      const out = await hubClient.deleteLawyerInstruction(docId, task.id);
      applyInstructionsList(docId, out.lawyerInstructions, out.logs);
      const undoStillVisible =
        deleteUndoNoticeIdRef.current !== null && getNoticeSnapshot()?.id === deleteUndoNoticeIdRef.current;
      const baseStack = undoStillVisible
        ? deletedTaskUndoStackRef.current.filter((entry) => entry.docId === docId && entry.taskId !== task.id)
        : [];
      deletedTaskUndoStackRef.current = [...baseStack, { docId, taskId: task.id, seq: task.seq }];
      showDeleteUndoNotice(docId);
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się usunąć zadania dla Asystenta.'), 'error');
    }
  });

  const handleUnbindT3Thread = useStableHandler(async (): Promise<void> => {
    try {
      const out = await hubClient.unbindT3Thread();
      setAssistantListenerCount(out.listenerCount);
      setT3ThreadBound(out.t3Bound);
      notify(t('Odłączono rozmowę T3 Code.'));
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się odłączyć rozmowy T3 Code.'), 'error');
    }
  });

  const handleDispatchTasks = useStableHandler(async (): Promise<boolean> => {
    if (!model) return false;
    try {
      const out = await hubClient.dispatchLawyerInstructions(model.docId, 'manual');
      if (out.logs) setLogs(out.logs);
      if (out.deliveryError) {
        notify(
          t`Nie udało się wybudzić T3 Code (${out.deliveryError}) — użyj „Kopiuj dla Asystenta” albo podepnij rozmowę ponownie.`,
          'error',
        );
      } else if (out.deliveredCount > 0) {
        notify(t`Wysłano zadania dla Asystenta (${out.taskCount}) — Asystent właśnie nad nimi pracuje.`);
      } else {
        notify(
          t`Zadania (${out.taskCount}) są gotowe, ale żaden czat nie jest podpięty — użyj „Kopiuj dla Asystenta” albo podepnij rozmowę T3 Code / hook Claude Code.`,
          'info',
        );
      }
      return true;
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się wysłać zadań do Asystenta.'), 'error');
      return false;
    }
  });

  const handleClearDoneTasks = useStableHandler(async (): Promise<void> => {
    if (!model) return;
    try {
      const out = await hubClient.clearDoneLawyerInstructions(model.docId);
      applyInstructionsList(model.docId, out.lawyerInstructions, out.logs);
      if (out.removedCount > 0) {
        notify(t`Usunięto zrobione zadania (${out.removedCount}).`);
      }
    } catch (err) {
      notify(err instanceof Error ? err.message : t('Nie udało się usunąć zrobionych zadań.'), 'error');
    }
  });

  const handleCopyAllTasks = useStableHandler((tasks: readonly LawyerInstructionView[]) => {
    if (!model || tasks.length === 0) return;
    const md = formatTasksForAssistant(model.fileName, model.docRevision, tasks);
    void copyPlainText(md).then((ok) => {
      if (ok) notify(t`Skopiowano zadania dla Asystenta (${tasks.length}) do schowka.`);
      else notify(t('Nie udało się skopiować zadań do schowka.'), 'error');
    });
  });

  const handleJumpToTask = useStableHandler((task: LawyerInstructionView) => {
    const stableId = task.mergedIntoStableId ?? task.stableIds[0];
    if (!stableId) return;
    const hex = stableId.replace(/^pid_/i, '');
    const ok = folioRef.current?.highlightPassage(hex, task.quote, task.prefix, task.suffix);
    if (!ok && task.anchorId) {
      handleJumpToAnchor(task.anchorId);
    }
  });

  const handleJumpToLinkedChange = useStableHandler((changeId: string) => {
    const matched = snapshot?.trackedChanges.find((c) => c.changeId === changeId);
    if (!matched) {
      notify(t('Powiązana zmiana została już rozstrzygnięta.'));
      return;
    }
    if ((matched.author !== 'Asystent' || matched.approved) && reviewScope === 'assistant') {
      onChangeReviewScope('all');
    }
    handleJumpToAnchor(matched.anchorId, matched.changeId);
  });

  const handleJumpToLinkedComment = useStableHandler((commentId: string) => {
    const matched = snapshot?.comments.find((c) => c.id === commentId || c.stableId === commentId);
    if (!matched) {
      notify(t('Powiązany komentarz został już usunięty.'));
      return;
    }
    if (matched.author !== 'Asystent' && reviewScope === 'assistant') {
      onChangeReviewScope('all');
    } else if (reviewScope === 'needs_attention' && !matched.needsVerification) {
      onChangeReviewScope('all');
    }
    if (matched.anchorId) {
      handleJumpToAnchor(matched.anchorId);
    }
    window.requestAnimationFrame(() => {
      const card = document.querySelector(
        `[data-testid="inspector-comment-card"][data-comment-id="${CSS.escape(matched.id)}"]`,
      );
      if (card instanceof HTMLElement) {
        card.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    });
  });

  const handleCancelComposer = useStableHandler(() => {
    if (model) setComposerTarget(model.docId, null);
    window.requestAnimationFrame(() => {
      folioRef.current?.focusEditor();
    });
  });

  const lawyerTasksProps = useMemo<LawyerTasksSectionProps>(
    () => ({
      tasks: snapshot?.lawyerInstructions ?? [],
      composerTarget,
      hasCurrentSelection,
      assistantListenerCount,
      t3ThreadBound,
      claudeHookConnected,
      onUnbindT3Thread: handleUnbindT3Thread,
      autoSendTasks,
      onToggleAutoSend: handleToggleAutoSendTasks,
      onDispatchTasks: handleDispatchTasks,
      onCancelComposer: handleCancelComposer,
      onCreateTask: handleCreateTask,
      onUpdateTask: handleUpdateTask,
      onRepinTask: handleRepinTask,
      onDeleteTask: handleDeleteTask,
      onClearDone: handleClearDoneTasks,
      onCopyAllForAssistant: handleCopyAllTasks,
      onJumpToTask: handleJumpToTask,
      onJumpToLinkedChange: handleJumpToLinkedChange,
      onJumpToLinkedComment: handleJumpToLinkedComment,
      drafts: composerDrafts,
      docId: model?.docId,
      onReturnToDocument: returnToDocument,
    }),
    [
      snapshot?.lawyerInstructions,
      composerTarget,
      hasCurrentSelection,
      assistantListenerCount,
      t3ThreadBound,
      claudeHookConnected,
      handleUnbindT3Thread,
      autoSendTasks,
      handleToggleAutoSendTasks,
      handleDispatchTasks,
      handleCancelComposer,
      handleCreateTask,
      handleUpdateTask,
      handleRepinTask,
      handleDeleteTask,
      handleClearDoneTasks,
      handleCopyAllTasks,
      handleJumpToTask,
      handleJumpToLinkedChange,
      handleJumpToLinkedComment,
    ],
  );

  const openLawyerTasksCount = useMemo(
    () => (snapshot?.lawyerInstructions ?? []).filter((task) => task.status === 'open').length,
    [snapshot?.lawyerInstructions],
  );
  dispatchTasksRef.current = () => {
    if (openLawyerTasksCount <= 0 || assistantListenerCount <= 0) return false;
    void handleDispatchTasks();
    return true;
  };
  /**
   * R6: opens a `.redline.docx` file in read-only preview without creating `.asystent.*` or a session.
   * When leaving the live Folio editor, flushes pending edits first via `leave()` so no typing is lost.
   */
  const handleCommentsSidebarSurfaceChange = useCallback((surface: 'drawer' | 'column' | null) => {
    if (surface === 'drawer') {
      if (sidebarOpenRef.current) {
        autoCollapsedSidebarForCommentsRef.current = true;
        setSidebarOpen(false);
      }
    } else if (surface === null && autoCollapsedSidebarForCommentsRef.current) {
      autoCollapsedSidebarForCommentsRef.current = false;
      setSidebarOpen(true);
    }
  }, []);

  useEffect(() => {
    if (!externalChange) return;
    dismissNoticeIf(
      (prev) =>
        prev.kind === 'info' ||
        (prev.kind === 'error' && /zmienił się na dysku poza TropWord|usunięty z dysku/i.test(prev.message)),
    );
  }, [externalChange]);

  const handleOpenRedlinePreview = async (relativePath: string) => {
    const seq = ++redlineSeq.current;
    const leavingEditor = !redlinePreview && windowReady ? folioRef.current : null;
    setIsOpeningRedline(true);
    leavingEditor?.freeze();
    try {
      if (leavingEditor && !(await leavingEditor.leave())) {
        notify(LEAVE_REFUSED_MESSAGE, 'error');
        throw new Error(LEAVE_REFUSED_MESSAGE);
      }
      const preview = await hubClient.getRedlinePreview(relativePath);
      if (seq !== redlineSeq.current) {
        // Superseded by a newer preview open, exit, or document switch — do NOT unfreeze the editor here;
        // the newer operation owns the freeze lifecycle (same invariant as switchDocument).
        return;
      }
      const refused = leavingEditor?.unfreeze(false) ?? 0;
      if (refused > 0) setSwitchDropped((count) => count + refused);
      setRedlinePreview(preview);
      setRedlineActiveChangeId(preview.trackedChanges[0]?.changeId ?? null);
      setShowCompareModal(false);
      setShowDocPicker(false);
      if (diskCompareRef.current) dismissDiskCompare();
      autoCollapsedSidebarForCommentsRef.current = false;
      dismissNotice();
    } catch (err) {
      if (seq === redlineSeq.current) leavingEditor?.unfreeze(true);
      const msg = err instanceof Error ? err.message : t('Nie udało się otworzyć podglądu porównania.');
      if (msg !== LEAVE_REFUSED_MESSAGE) notify(msg, 'error');
      throw err;
    } finally {
      if (seq === redlineSeq.current) setIsOpeningRedline(false);
    }
  };

  const handleExitRedlinePreview = () => {
    redlineSeq.current += 1;
    setIsOpeningRedline(false);
    setRedlinePreview(null);
    setRedlineActiveChangeId(null);
    setReloadNonce((n) => n + 1);
  };

  const handleJumpToRedlineAnchor = (anchorId: string, changeId?: string) => {
    if (changeId) setRedlineActiveChangeId(changeId);
    const paraId = redlinePreview?.paraIds[anchorId];
    if (!paraId) {
      notify(t`Nie udało się przewinąć podglądu do akapitu ${anchorId}.`, 'error');
      return;
    }
    if (!redlinePreviewRef.current?.scrollToParaId(paraId)) {
      window.setTimeout(() => {
        redlinePreviewRef.current?.scrollToParaId(paraId);
      }, 150);
    }
  };

  const isRedlinePreview = redlinePreview !== null;

  const commandPaletteItems = useMemo<CommandPaletteItem[]>(() => {
    const items: CommandPaletteItem[] = [
      {
        id: 'new-doc',
        opensWindow: true,
        label: t('Nowy dokument (Legal Design)'),
        description: t('Utwórz czysty plik .docx z szablonu (Umowa B2B, Pismo/Wezwanie, Pusty) w trybie Własny projekt'),
        keywords: t('nowy dokument utwórz szablon umowa pismo wezwanie legal design'),
        onSelect: () => {
          setShowNewDocModal(true);
          void refreshWorkspaceList();
        },
      },
      {
        id: 'switch-doc',
        opensWindow: true,
        label: t('Zmień lub wgraj dokument'),
        description: t('Otwórz inny plik .docx, podgląd .redline.docx albo przywróć oryginał'),
        keywords: t('plik otwórz dokument wgraj oryginał'),
        onSelect: () => {
          void handleOpenDocPicker();
        },
      },
      {
        id: 'toggle-formatting',
        label: formattingOpen ? t('Ukryj pasek formatowania') : t('Pokaż pasek formatowania'),
        description: t('Narzędzia stylów, pogrubienia, list numerowanych i linijki'),
        shortcut: '⌘⌥R',
        keywords: t('formatuj edycja pasek narzędzi styl pogrubienie'),
        disabled: isRedlinePreview || !windowReady,
        active: formattingOpen,
        onSelect: () => setFormattingOpen((v) => !v),
      },
      {
        id: 'toggle-outline',
        label: outlineOpen ? t('Ukryj konspekt dokumentu') : t('Pokaż konspekt dokumentu'),
        description: t('Lewy pasek nawigacji po nagłówkach umowy'),
        shortcut: '⌘\\',
        keywords: t('konspekt spis treści nagłówki outline'),
        disabled: isRedlinePreview || !windowReady,
        active: outlineOpen,
        onSelect: () => setOutlineOpen((v) => !v),
      },
      {
        id: 'save-working-copy',
        label: t('Zapisz kopię roboczą'),
        description: t('Wymuś zapisanie bieżącego stanu do pliku .asystent.docx'),
        shortcut: '⌘S',
        keywords: t('zapisz kopię roboczą save'),
        disabled: isRedlinePreview || isSaving,
        onSelect: () => {
          void handleSaveWorkingCopy();
        },
      },
      {
        id: 'assign-assistant-task',
        label: t('Zleć Asystentowi zaznaczony fragment'),
        description: t('Dodaj prywatne zadanie dla Asystenta do zaznaczonego fragmentu lub akapitu'),
        shortcut: '⌘⇧.',
        keywords: t('zleć asystentowi zadanie fragment kolejka prywatne'),
        disabled: isRedlinePreview || !windowReady,
        onSelect: () => {
          const captured = folioRef.current?.captureSelection() ?? null;
          if (!captured) {
            notify(t('Kliknij w treść dokumentu lub zaznacz fragment, aby zlecić zadanie Asystentowi.'), 'error');
            return;
          }
          // Open after CommandPaletteModal unmounts so its focus restoration does not steal focus from the textarea.
          window.setTimeout(() => handleRequestAssignTask(captured), 0);
        },
      },
      {
        id: 'compare-versions',
        opensWindow: true,
        label: t('Porównaj wersje dokumentów'),
        description: t('Utwórz redline między dwiema wersjami umowy'),
        keywords: t('porównaj wersje redline diff'),
        onSelect: () => {
          void handleOpenCompareModal();
        },
      },
      {
        id: 'run-audit',
        label: t('Uruchom audyt prawniczy'),
        description: t('Deterministyczne sprawdzenie definicji, odesłań, cytowań i braków przed wysłaniem'),
        keywords: t('audyt prawniczy definicje odesłania cytowania przed wysłaniem'),
        disabled: isRedlinePreview,
        onSelect: () => {
          setSidebarOpen(true);
          setInspectorTab('audit');
          void handleRunAudit();
        },
      },
      {
        id: 'export-client',
        opensWindow: true,
        label: t('Eksportuj dla klienta'),
        description: t('Wygeneruj .klient.docx, .final.docx lub .final.pdf'),
        keywords: 'eksportuj klient final pdf docx',
        disabled: isRedlinePreview,
        onSelect: () => setShowExportModal(true),
      },
      {
        id: 'mcp-connect',
        opensWindow: true,
        label: t('Połączenie z asystentem AI (MCP)'),
        description: t('Konfiguracja klienta MCP i dziennik sesji'),
        keywords: t('połączenie asystent mcp konfiguracja dziennik'),
        onSelect: () => setShowMcpModal(true),
      },
      {
        id: 'mode-review',
        label: t('Tryb pracy: Recenzja umowy'),
        description: t('Edycje zapisują się jako Track Changes'),
        keywords: 'tryb recenzja track changes',
        disabled: isRedlinePreview,
        active: model?.mode === 'review',
        onSelect: () => {
          void handleChangeMode('review');
        },
      },
      {
        id: 'mode-draft',
        label: t('Tryb pracy: Własny projekt'),
        description: t('Edycja bezpośrednia bez znaczników zmian'),
        keywords: t('tryb własny projekt draft edycja'),
        disabled: isRedlinePreview,
        active: model?.mode === 'draft',
        onSelect: () => {
          void handleChangeMode('draft');
        },
      },
      {
        id: 'toggle-sidebar',
        label: sidebarOpen ? t('Zwiń panel zmian') : t('Rozwiń panel zmian'),
        description: t('Prawy panel propozycji zmian i audytu'),
        keywords: 'panel boczny zmiany inspektor',
        onSelect: () => {
          autoCollapsedSidebarForCommentsRef.current = false;
          setSidebarOpen((v) => !v);
        },
      },
      {
        id: 'toggle-theme',
        label: isDarkTheme ? t('Przełącz na jasny wygląd') : t('Przełącz na ciemny wygląd'),
        description: t('Zmień motyw interfejsu (kartka dokumentu pozostaje biała)'),
        keywords: t('motyw temat wygląd ciemny jasny dark light theme'),
        onSelect: handleToggleTheme,
      },
      {
        id: 'toggle-language',
        label: lang === 'pl' ? 'English' : 'Polski',
        description: lang === 'pl' ? 'Switch the interface to English' : 'Przełącz interfejs na polski',
        keywords: 'język language english angielski polski polish',
        onSelect: () => setLang(lang === 'pl' ? 'en' : 'pl'),
      },
      {
        id: 'shortcuts-help',
        opensWindow: true,
        label: t('Skróty klawiaturowe'),
        description: t('Lista skrótów nawigacji i decyzji (J, K, A, R, /, ⌘K)'),
        shortcut: '?',
        keywords: t('skróty klawiaturowe pomoc'),
        onSelect: () => reviewFlow.openShortcutsHelp(),
      },
    ];
    return items;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [formattingOpen, outlineOpen, isRedlinePreview, windowReady, isSaving, model?.mode, sidebarOpen, isDarkTheme, handleToggleTheme, lang]);

  // Cards name a paragraph by its real place in the body ("akapit 7"), not by the digits of its internal id.
  const anchorLabeler = useMemo(
    () => makeAnchorLabeler(snapshot?.anchorOrder ?? snapshot?.anchors.map((anchor) => anchor.anchorId)),
    [snapshot?.anchorOrder, snapshot?.anchors],
  );

  if (loading) {
    return (
      <div className="h-screen flex items-center justify-center bg-chrome text-ui text-muted">{t('Łączenie z lokalnym Hubem TropWord…')}</div>
    );
  }

  if (loadError) {
    return (
      <div className="h-screen flex items-center justify-center bg-chrome p-6">
        <div className="max-w-md w-full bg-card border border-rule rounded-[12px] shadow-dialog p-6 space-y-3">
          <h1 className="text-dialog-title font-medium text-heading">{t('Nie można uruchomić sesji')}</h1>
          <p className="text-ui text-muted">
            {tm(loadError)}
          </p>
          <button
            type="button"
            onClick={() => window.location.reload()}
            className="px-3 py-2 text-ui font-medium action-primary"
          >{t('Odśwież sesję')}</button>
        </div>
      </div>
    );
  }

  if (!model || !snapshot) {
    return (
      <>
        <EmptyWorkspaceView
          workspaceDir={workspaceDir}
          files={workspaceFiles}
          initialError={emptyWorkspaceError}
          onNewDocument={() => setShowNewDocModal(true)}
          onUploadFile={(file) => switchDocument(() => hubClient.uploadDocx(file), (uploaded) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            setEmptyWorkspaceError(null);
            applyDocState(uploaded);
            setLogs(uploaded.logs ?? []);
            setActiveChangeId(null);
            void refreshWorkspaceList();
            notify(t`Wgrano i otwarto plik: ${uploaded.model.fileName}`);
            wantCaret(uploaded.model.docId);
          })}
          onOpenFile={(relPath) => switchDocument(() => hubClient.openDocument(relPath, 'review'), (opened) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(opened.externalChange ?? null);
            setEmptyWorkspaceError(null);
            applyDocState(opened);
            setLogs(opened.logs ?? []);
            setActiveChangeId(null);
            notify(t`Otwarto dokument: ${opened.model.fileName}`);
            wantCaret(opened.model.docId);
          })}
          onRefresh={async () => {
            const ws = await hubClient.listWorkspaceFiles();
            setWorkspaceFiles(ws.files);
            setRedlineFiles(ws.redlineFiles ?? []);
            setSentFiles(ws.sentFiles ?? []);
            if (ws.files.length > 0) {
              await switchDocument(() => hubClient.openDocument(ws.files[0].relativePath, 'review'), (opened) => {
                redlineSeq.current += 1;
                setRedlinePreview(null);
                setRedlineActiveChangeId(null);
                setExternalChange(opened.externalChange ?? null);
                setEmptyWorkspaceError(null);
                applyDocState(opened);
                setLogs(opened.logs ?? []);
                setActiveChangeId(null);
                notify(t`Otwarto dokument: ${opened.model.fileName}`);
                wantCaret(opened.model.docId);
              });
            }
          }}
        />
        <Suspense fallback={null}>
          {showNewDocModal && (
            <NewDocumentModal
              existingFileNames={workspaceFiles.map((f) => f.fileName)}
              onClose={() => setShowNewDocModal(false)}
              onCreate={(input) => switchDocument(() => hubClient.createDocument(input), (created) => {
                redlineSeq.current += 1;
                setShowNewDocModal(false);
                setRedlinePreview(null);
                setRedlineActiveChangeId(null);
                setExternalChange(null);
                setEmptyWorkspaceError(null);
                applyDocState(created);
                setLogs(created.logs ?? []);
                setActiveChangeId(null);
                setFormattingOpen(true);
                void refreshWorkspaceList();
                notify(t`Utworzono i otwarto w trybie Własny projekt: ${created.model.fileName}`);
                wantCaret(created.model.docId);
              })}
            />
          )}
        </Suspense>
      </>
    );
  }

  return (
    <AnchorLabelContext.Provider value={anchorLabeler}>
    <div className="h-screen flex flex-col overflow-hidden bg-chrome">
      <TopBar
        fileName={redlinePreview ? redlinePreview.fileName : model.fileName}
        mode={model.mode}
        wsConnected={wsConnected}
        folioSync={redlinePreview || !windowReady ? null : folioSync}
        hubSessionLost={!redlinePreview && Boolean(hubSessionLost)}
        isSaving={isSaving}
        isComparing={isComparing}
        isRedlinePreview={isRedlinePreview}
        outlineOpen={outlineOpen}
        formattingOpen={formattingOpen}
        sidebarOpen={sidebarOpen}
        openChangeCount={
          redlinePreview
            ? redlinePreview.trackedChanges.length
            : collapseCompanionParagraphMarks(snapshot.trackedChanges).length
        }
        isDarkTheme={isDarkTheme}
        onOpenDocPicker={handleOpenDocPicker}
        onChangeMode={handleChangeMode}
        onToggleOutline={windowReady ? handleToggleOutline : undefined}
        onToggleFormatting={windowReady ? handleToggleFormatting : undefined}
        onOpenMcpModal={handleOpenMcpModal}
        onOpenCompareModal={handleOpenCompareModalClick}
        onSaveWorkingCopy={handleSaveWorkingCopy}
        onOpenExportModal={handleOpenExportModal}
        onOpenCommandPalette={handleOpenCommandPalette}
        onOpenShortcutsHelp={reviewFlow.openShortcutsHelp}
        onToggleTheme={handleToggleTheme}
        onToggleSidebar={handleToggleSidebar}
      />

      {redlinePreview && (
        <div
          role="region"
          aria-label={t('Podgląd porównania tylko do odczytu')}
          data-testid="redline-preview-banner"
          className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center justify-between gap-3 border-b bg-check-soft text-check border-check-strong"
        >
          <div className="flex items-center gap-2 min-w-0">
            <Eye className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span className="min-w-0">
              {t`Podgląd porównania (tylko do odczytu): ${redlinePreview.fileName} — plik nie jest edytowany ani nie tworzy kopii roboczej.`}
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <a
              href={redlinePreview.downloadUrl}
              download={redlinePreview.fileName}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper text-ink border border-check-strong transition-colors"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{t('Pobierz')}</span>
            </a>
            <button
              type="button"
              data-testid="exit-redline-preview-btn"
              onClick={handleExitRedlinePreview}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-meta font-medium action-primary transition-colors"
            >
              <ArrowLeft className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{t('Wróć do dokumentu roboczego')}</span>
            </button>
          </div>
        </div>
      )}

      {connectionState !== 'connected' && (
        <div role="status" data-testid="hub-connection" className="shrink-0 px-4 lg:px-6 py-2 text-label border-b border-danger-strong bg-danger-soft text-danger">
          {connectionState === 'session-lost'
            ? SESSION_LOST_MESSAGE
            : t('Brak połączenia z Hubem TropWord; ponawiam połączenie i uwierzytelnienie. Zmiany z okna zapiszą się po odzyskaniu połączenia.')}
        </div>
      )}

      {connectingDropped > 0 && (
        <div role="alert" data-testid="connecting-dropped-input" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center justify-between gap-3 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-0 flex-1">{CONNECTING_DROPPED_MESSAGE(connectingDropped)}</span>
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors" onClick={() => setConnectingDropped(0)}>{t('Rozumiem')}</button>
        </div>
      )}

      {switchDropped > 0 && (
        <div role="alert" data-testid="switch-dropped-input" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center justify-between gap-3 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-0 flex-1">{SWITCH_DROPPED_MESSAGE(switchDropped)}</span>
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors" onClick={() => setSwitchDropped(0)}>{t('Rozumiem')}</button>
        </div>
      )}

      {/* R4g D10: a package with unusual namespace prefixes is announced at opening, with the sentence the export refuses with */}
      {!redlinePreview && snapshot?.namespaceWarning && (
        <div role="alert" data-testid="namespace-warning" className="shrink-0 px-4 lg:px-6 py-2 text-label border-b bg-danger-soft text-danger border-danger-strong">
          {snapshot.namespaceWarning}
        </div>
      )}

      {/* R-WC2: X.asystent.docx differed from sidecar workingSha256 on load; metadata was re-paired by content fingerprint */}
      {!redlinePreview && snapshot?.externalWorkingCopyWarning && (
        <div
          role="alert"
          data-testid="external-working-copy-warning"
          className={`shrink-0 px-4 lg:px-6 py-2 text-label border-b ${
            snapshot.externalWorkingCopyWarning.flaggedChangeIds.length > 0
              ? 'bg-danger-soft text-danger border-danger-strong'
              : 'bg-check-soft text-check border-check-strong'
          }`}
        >
          {tm(snapshot.externalWorkingCopyWarning.message)}
        </div>
      )}

      {/* R-WC5 (G4): suspected default editor aliases (e.g. WordCraft User) or variants of lawyer's name */}
      {!redlinePreview && snapshot?.authorAliasWarnings && snapshot.authorAliasWarnings.length > 0 && (
        <div
          role="region"
          aria-label={t('Ostrzeżenie o aliasach autora')}
          data-testid="author-alias-warning"
          className="shrink-0 px-4 lg:px-6 py-2 text-label border-b bg-check-soft text-check border-check-strong space-y-1.5"
        >
          {snapshot.authorAliasWarnings.map((warning) => (
            <div key={warning.alias} className="flex flex-wrap items-center justify-between gap-2">
              <span className="min-w-0 flex-1">{tm(warning.message)}</span>
              <button
                type="button"
                data-testid="confirm-author-alias-btn"
                data-alias={warning.alias}
                disabled={busyAlias !== null}
                onClick={() => void handleSetAuthorAlias(warning.alias, true).catch(() => undefined)}
                className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-check-strong shrink-0 disabled:opacity-50 transition-colors"
              >
                {busyAlias === warning.alias
                  ? t('Zapisywanie…')
                  : t`Traktuj „${warning.alias}” jako własnego autora`}
              </button>
            </div>
          ))}
        </div>
      )}

      {/* R-WC1 / R-WC3: external disk change to X.docx or X.asystent.docx with reload, compare-disk and save-copy */}
      {!redlinePreview && externalChange && (
        <div role="alert" data-testid="external-change-banner" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center gap-2.5 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-[260px] flex-1">{tm(externalChange.message)}</span>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={isReloading || isSavingCopy}
              onClick={() => void handleReloadFromDisk(false)}
              className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
            >
              {isReloading ? t('Przeładowywanie…') : t('Przeładuj z dysku')}
            </button>
            {externalChange.change !== 'removed' && externalChange.change !== 'unreadable' && (
              <button
                type="button"
                disabled={isReloading || isComparing || isSavingCopy}
                onClick={() => void handleCompareWithDisk()}
                className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
              >
                {isComparing && diskCompare ? t('Porównywanie…') : t('Porównaj z wersją na dysku (redline)')}
              </button>
            )}
            <button
              type="button"
              disabled={isReloading || isSavingCopy}
              onClick={() => void handleSaveSessionAsCopy()}
              className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
            >
              {isSavingCopy ? t('Zapisywanie kopii…') : t('Zignoruj i zapisz jako kopię')}
            </button>
          </div>
        </div>
      )}

      {/* QA P1-2: the restarted hub has no session of this document and the window holds unsaved edits (or reopening failed) */}
      {!redlinePreview && hubSessionLost && (
        <div role="alert" data-testid="hub-session-lost-banner" className="shrink-0 px-4 lg:px-6 py-2 text-label flex flex-wrap items-center gap-2.5 border-b bg-danger-soft text-danger border-danger-strong">
          <span className="min-w-[260px] flex-1">{tm(hubSessionLost.reason)}</span>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {windowReady && (
              <button
                type="button"
                onClick={() => void handleDownloadWindowVersion()}
                className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors"
              >{t('Pobierz moją wersję z okna (.docx)')}</button>
            )}
            <button
              type="button"
              disabled={isReopeningSession || !hubSessionLost.reopenPath}
              onClick={() => void handleReopenLostSession()}
              className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 disabled:opacity-50 transition-colors"
            >
              {isReopeningSession ? t('Otwieranie…') : t('Otwórz dokument ponownie')}
            </button>
          </div>
        </div>
      )}

      {/* High-contrast top banner ONLY for error notices; QA P1-4: never a second red banner repeating the external-change
          banner, the hub-restart banner or the editor window's own conflict strip. Info notices float inside canvas */}
      <NoticeHost
        variant="banner"
        suppressExternalChangeDuplicate={!redlinePreview && Boolean(externalChange)}
        suppressMessages={[
          ...(folioConflictReason ? [folioConflictReason] : []),
          ...(!redlinePreview && externalChange?.message ? [externalChange.message] : []),
          ...(!redlinePreview && hubSessionLost ? [hubSessionLost.reason, HUB_SESSION_LOST_MESSAGE] : []),
        ]}
      />

      {/* Main Split Workbench: A4 Document Canvas + Collapsible Right Inspector (isolated at z-10 so TopBar z-40 menus always paint above Folio's internal z-50 toolbar, while modals stay z-50 above TopBar) */}
      <div className="relative z-10 isolate flex-1 min-h-0 flex flex-col md:flex-row overflow-hidden">
        <div className="relative flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden">
          {redlinePreview ? (
            <Suspense fallback={<div className="flex-1 p-6 text-label text-muted">{t('Wczytywanie podglądu porównania…')}</div>}>
              <RedlinePreviewView
                key={redlinePreview.bytesUrl}
                ref={redlinePreviewRef}
                fileName={redlinePreview.fileName}
                bytesUrl={redlinePreview.bytesUrl}
                onNotice={notify}
              />
            </Suspense>
          ) : (
            <Suspense fallback={<div className="flex-1 p-6 text-label">{t('Wczytywanie edytora…')}</div>}>
              <FolioDocumentView
                key={`${model.docId}:${reloadNonce}`}
                ref={folioRef}
                docId={model.docId}
                mode={model.mode}
                lawyerAuthor={defaultAuthor || 'Prawnik'}
                outlineOpen={outlineOpen}
                formattingOpen={formattingOpen}
                commentCount={snapshot.comments.length}
                activeRevisionIds={activeRevisionIds}
                onSelectRevisionFromPage={handleSelectRevisionFromPage}
                onNotice={notify}
                onInputGuard={handleInputGuard}
                onReady={handleDocumentReady}
                onCommentsSidebarSurfaceChange={handleCommentsSidebarSurfaceChange}
                onSyncStatusChange={setFolioSync}
                onConflictChange={setFolioConflictReason}
                outerAlertMessage={hubSessionLost ? hubSessionLost.reason : (externalChange?.message ?? null)}
                sessionLost={Boolean(hubSessionLost)}
                lawyerInstructions={snapshot.lawyerInstructions}
                shareSelectionWithAssistant={shareSelectionWithAssistant}
                onHasSelectionChange={setHasCurrentSelection}
                onRequestAssignTask={handleRequestAssignTask}
                onCopySelectionReference={handleCopySelectionReference}
              />
            </Suspense>
          )}
        </div>

        {sidebarOpen && (
          <>
            <div
              data-testid="inspector-resize-handle"
              role="separator"
              aria-orientation="vertical"
              aria-label={t('Szerokość panelu bocznego')}
              aria-valuemin={INSPECTOR_WIDTH_MIN}
              aria-valuemax={INSPECTOR_WIDTH_MAX}
              aria-valuenow={inspectorWidth}
              tabIndex={0}
              data-dragging={isResizingInspector ? 'true' : 'false'}
              title={t('Przeciągnij, aby zmienić szerokość panelu (podwójne kliknięcie przywraca domyślną)')}
              className="hidden md:block inspector-split"
              onPointerDown={(e) => {
                if (e.button !== 0) return;
                e.preventDefault();
                beginInspectorResize(e.clientX);
                try {
                  e.currentTarget.setPointerCapture(e.pointerId);
                } catch {
                  // Synthetic mouse events in tests may not support pointer capture.
                }
              }}
              onDoubleClick={() => updateInspectorWidth(INSPECTOR_WIDTH_DEFAULT)}
              onKeyDown={(e) => {
                if (e.key === 'ArrowLeft') {
                  e.preventDefault();
                  updateInspectorWidth(inspectorWidth + INSPECTOR_WIDTH_STEP);
                } else if (e.key === 'ArrowRight') {
                  e.preventDefault();
                  updateInspectorWidth(inspectorWidth - INSPECTOR_WIDTH_STEP);
                } else if (e.key === 'Home') {
                  e.preventDefault();
                  updateInspectorWidth(INSPECTOR_WIDTH_MIN);
                } else if (e.key === 'End') {
                  e.preventDefault();
                  updateInspectorWidth(INSPECTOR_WIDTH_MAX);
                }
              }}
            />
            {redlinePreview ? (
              <RedlinePreviewPanel
                fileName={redlinePreview.fileName}
                trackedChanges={redlinePreview.trackedChanges}
                comments={redlinePreview.comments}
                activeChangeId={redlineActiveChangeId}
                shortcutsDisabled={showExportModal || showCompareModal || showMcpModal || showDocPicker || showNewDocModal || showCommandPalette}
                onJumpToAnchor={handleJumpToRedlineAnchor}
                width={inspectorWidth}
              />
            ) : (
              <InspectorPanel
                trackedChanges={snapshot.trackedChanges}
                comments={snapshot.comments}
                audit={audit}
                activeTab={inspectorTab}
                activeChangeId={activeChangeId}
                isAuditing={isAuditing}
                onChangeTab={setInspectorTab}
                onJumpToAnchor={handleJumpToAnchor}
                onAcceptChange={handleAcceptChange}
                onRejectChange={handleRejectChange}
                onAcceptAllAi={handleAcceptAllAi}
                isAcceptingAllAi={isAcceptingAllAi}
                onRunAudit={handleRunAudit}
                onResolveComment={handleResolveComment}
                onReplyComment={handleReplyComment}
                onDeleteAssistantThread={handleDeleteAssistantThread}
                onSetCommentInternal={handleSetCommentInternal}
                lostInternalMarks={snapshot?.lostInternalMarks}
                lawyerAuthor={defaultAuthor || 'Prawnik'}
                confirmedAuthorAliases={snapshot?.confirmedAuthorAliases}
                filterFocusNonce={filterFocusNonce}
                width={inspectorWidth}
                exportInfo={handoffExportInfo}
                onOpenExportModal={handleOpenExportModal}
                editorHasFocus={editorHasFocus}
                lawyerTasksProps={lawyerTasksProps}
                {...reviewFlow.inspectorProps}
              />
            )}
          </>
        )}
      </div>

      {/* Floating bottom-center info toast: fixed to the window, outside the isolated workbench (z-10) and above the
          modals (z-50), so a notice made while a dialog is open (e.g. a bulk decision in "Eksportuj dla klienta") is seen. */}
      <NoticeHost variant="toast" />

      {/* Modals (the heavy ones are lazy chunks, loaded when first opened) */}
      <Suspense fallback={null}>
      {showExportModal && (
        <ExportClientModal
          fileName={model.fileName}
          defaultAuthor={defaultAuthor}
          authorConfigured={authorConfigured}
          openVerificationFlags={audit?.summary.openVerificationFlags ?? 0}
          trackedChanges={snapshot.trackedChanges}
          comments={snapshot.comments}
          clientExportBlockers={snapshot.clientExportBlockers}
          cleanExportBlockers={snapshot.cleanExportBlockers}
          clientExportBlockersWithComments={snapshot.clientExportBlockersWithComments}
          hiddenText={snapshot.hiddenText}
          authorAliasWarnings={snapshot.authorAliasWarnings}
          confirmedAuthorAliases={snapshot.confirmedAuthorAliases}
          missingFonts={snapshot.missingFonts}
          assistantCommentCount={snapshot.assistantComments}
          exportListsReady={snapshot.exportInfoRevision === snapshot.docRevision}
          docRevision={snapshot.docRevision}
          openLawyerTasksCount={openLawyerTasksCount}
          onClose={() => setShowExportModal(false)}
          onExport={handleExportForClient}
          onExportPdf={handleExportPdf}
          onConfirmAuthorAlias={handleSetAuthorAlias}
          onAcceptChange={handleAcceptChange}
          onRejectChange={handleRejectChange}
          onAcceptAllByAuthor={handleAcceptAllByAuthor}
          onRejectAllByAuthor={handleRejectAllByAuthor}
        />
      )}

      {showCompareModal && (
        <CompareVersionsModal
          files={workspaceFiles}
          sentFiles={sentFiles}
          left={compareLeft}
          right={compareRight}
          leftPolicy={compareLeftPolicy}
          rightPolicy={compareRightPolicy}
          overwrite={compareOverwrite}
          isComparing={isComparing}
          result={compareResult}
          error={compareError}
          diskCompare={diskCompare}
          onChangeLeft={(value) => {
            setCompareLeft(value);
            resetCompareOutcome();
          }}
          onChangeRight={(value) => {
            setCompareRight(value);
            resetCompareOutcome();
          }}
          onChangeLeftPolicy={setCompareLeftPolicy}
          onChangeRightPolicy={setCompareRightPolicy}
          onChangeOverwrite={setCompareOverwrite}
          onSubmit={() => {
            void handleRunCompare();
          }}
          isOpeningRedline={isOpeningRedline}
          onOpenRedlinePreview={(fileName) => {
            void handleOpenRedlinePreview(fileName).catch(() => undefined);
          }}
          onClose={() => {
            setShowCompareModal(false);
            if (diskCompare) dismissDiskCompare();
          }}
        />
      )}

      {showMcpModal && (
        <McpConnectModal
          docId={model.docId}
          workspaceDir={workspaceDir}
          defaultAuthor={defaultAuthor}
          hubPort={hubPort}
          mcpBinPath={mcpBinPath}
          desktopBundle={desktopBundle}
          anchors={snapshot.anchors}
          trackedChanges={snapshot.trackedChanges}
          workMode={model.mode}
          logs={logs}
          onClose={() => setShowMcpModal(false)}
          onExecuteTool={handleExecuteMcpTool}
          shareSelectionWithAssistant={shareSelectionWithAssistant}
          onChangeShareSelectionWithAssistant={handleChangeShareSelection}
          t3ThreadBound={t3ThreadBound}
          onUnbindT3Thread={handleUnbindT3Thread}
        />
      )}

      {showDocPicker && (
        <DocumentPickerModal
          files={workspaceFiles}
          redlineFiles={redlineFiles}
          currentFileName={model.fileName}
          activeRedlineFileName={redlinePreview?.fileName ?? null}
          workspaceDir={workspaceDir}
          onClose={() => setShowDocPicker(false)}
          onNewDocument={() => {
            setShowDocPicker(false);
            setShowNewDocModal(true);
          }}
          onOpenRedlinePreview={(relPath) => handleOpenRedlinePreview(relPath)}
          onOpenFile={(relPath) => switchDocument(() => hubClient.openDocument(relPath, 'review'), (opened) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(opened.externalChange ?? null);
            applyDocState(opened);
            setLogs(opened.logs ?? []);
            setActiveChangeId(null);
            notify(t`Otwarto dokument: ${opened.model.fileName}`);
            wantCaret(opened.model.docId);
          })}
          onUploadFile={(file) => switchDocument(() => hubClient.uploadDocx(file), (uploaded) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            applyDocState(uploaded);
            setLogs(uploaded.logs ?? []);
            setActiveChangeId(null);
            void refreshWorkspaceList();
            notify(t`Wgrano i otwarto plik: ${uploaded.model.fileName}`);
            wantCaret(uploaded.model.docId);
          })}
          onResetCurrent={() => switchDocument(() => hubClient.resetToOriginal(model.docId), (reset) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            applyDocState(reset);
            setLogs(reset.logs ?? []);
            setActiveChangeId(null);
            setReloadNonce((n) => n + 1);
            notify(t('Przywrócono stan z pliku oryginalnego (read-only).'));
          })}
        />
      )}
      {showNewDocModal && (
        <NewDocumentModal
          existingFileNames={workspaceFiles.map((f) => f.fileName)}
          onClose={() => setShowNewDocModal(false)}
          onCreate={(input) => switchDocument(() => hubClient.createDocument(input), (created) => {
            redlineSeq.current += 1;
            setRedlinePreview(null);
            setRedlineActiveChangeId(null);
            setExternalChange(null);
            applyDocState(created);
            setLogs(created.logs ?? []);
            setActiveChangeId(null);
            setFormattingOpen(true);
            void refreshWorkspaceList();
            notify(t`Utworzono i otwarto w trybie Własny projekt: ${created.model.fileName}`);
            wantCaret(created.model.docId);
          })}
        />
      )}
      {reviewFlow.showShortcutsHelp && (
        <ShortcutsHelpModal onClose={reviewFlow.closeShortcutsHelp} />
      )}
      {showCommandPalette && (
        <CommandPaletteModal
          items={commandPaletteItems}
          onClose={() => setShowCommandPalette(false)}
        />
      )}
      </Suspense>
    </div>
    </AnchorLabelContext.Provider>
  );
}
