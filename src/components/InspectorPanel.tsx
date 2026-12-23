import { type CSSProperties, memo, useEffect, useMemo, useRef, useState } from 'react';
import {
  isChangeActionAvailable,
  isCleanExportBlockedByChange,
  type AuditCheckType,
  type CommentThread,
  type LegalAuditOptions,
  type LegalAuditReport,
  type TrackedChangeSummary,
} from '../core/types';
import {
  collapseCompanionParagraphMarks,
  collectReviewAuthors,
  filterCommentThreads,
  filterTrackedChanges,
  isAuditFindingNeedsAttention,
  isChangeNeedsAttention,
  isCommentNeedsAttention,
  normalizeSearchQuery,
  orderChangesForVisualReview,
  type ReviewScope,
} from './review-flow';
import { AuditTab } from './inspector/AuditTab';
import { ChangesTab } from './inspector/ChangesTab';
import type { LawyerTasksSectionProps } from './inspector/LawyerTasksSection';
import { InspectorTabsHeader } from './inspector/InspectorTabsHeader';
import {
  buildHandoffExportNotices,
  withOrphanSpaceVisibility,
  type CleanExportBlockKind,
  type ReviewHandoffExportInfo,
} from './inspector/inspector-format';
import { t, useLang } from '../i18n';

export type { ReviewHandoffExportInfo };

interface InspectorPanelProps {
  trackedChanges: TrackedChangeSummary[];
  comments: CommentThread[];
  audit: LegalAuditReport | null;
  activeTab: 'changes' | 'audit';
  activeChangeId: string | null;
  isAuditing: boolean;
  onChangeTab: (tab: 'changes' | 'audit') => void;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
  onAcceptAllAi: (changeIds: string[]) => void;
  isAcceptingAllAi?: boolean;
  onRunAudit: (options?: LegalAuditOptions) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  /** Reply in a comment thread, written as the lawyer. */
  onReplyComment?: (commentId: string, body: string) => Promise<void | boolean>;
  /** R4g D9: deletes the whole thread of the assistant (the caller asks for the confirmation). */
  onDeleteAssistantThread?: (comment: CommentThread) => void;
  /** R4g B5: marks a comment of the lawyer internal, or takes the mark off. */
  onSetCommentInternal?: (commentId: string, internal: boolean) => void;
  /** The name of the lawyer: only comments under it can be marked internal. */
  lawyerAuthor?: string;
  /** R-WC5 (G4): confirmed own-author aliases for this document (allows marking their comments internal too). */
  confirmedAuthorAliases?: readonly string[];
  /** R4j C: marks "internal" whose comment is not in the file any more; they block the export for the other side until the lawyer takes them off. */
  lostInternalMarks?: Array<{ stableId: string; preview: string }>;
  /** R-UX1 optional controlled review flow props (standalone renders fall back to internal state). */
  reviewScope?: ReviewScope;
  onChangeReviewScope?: (scope: ReviewScope) => void;
  reviewAuthor?: string;
  onChangeReviewAuthor?: (author: string) => void;
  reviewSearch?: string;
  onChangeReviewSearch?: (query: string) => void;
  onClearReviewFilters?: () => void;
  autoAdvance?: boolean;
  onChangeAutoAdvance?: (enabled: boolean) => void;
  onOpenShortcutsHelp?: () => void;
  onStepChange?: (direction: 'next' | 'prev') => void;
  /** Incremented by the `/` shortcut in App to open & focus the filter drawer. */
  filterFocusNonce?: number;
  /** Desktop panel width in px (resizable via splitter in App). */
  width?: number;
  /** Stage 3 #3: live export readiness summary for the calm "Gotowe -> Audyt -> Eksport" hand-off card. */
  exportInfo?: ReviewHandoffExportInfo;
  /** Stage 3 #3: opens ExportClientModal directly from the hand-off card. */
  onOpenExportModal?: () => void;
  /** Stage 3 #1b: true while focus is inside the ProseMirror document editor (review shortcuts A/R/J/K paused). */
  editorHasFocus?: boolean;
  /** Zadania dla Asystenta: optional collapsible task queue mounted at top of ChangesTab (renders null when empty). */
  lawyerTasksProps?: LawyerTasksSectionProps;
}

function InspectorPanelImpl({
  trackedChanges: rawTrackedChanges,
  comments,
  audit,
  activeTab,
  activeChangeId,
  isAuditing,
  onChangeTab,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
  onAcceptAllAi,
  isAcceptingAllAi = false,
  onRunAudit,
  onResolveComment,
  onReplyComment,
  onDeleteAssistantThread,
  onSetCommentInternal,
  lostInternalMarks,
  lawyerAuthor,
  confirmedAuthorAliases,
  reviewScope: controlledScope,
  onChangeReviewScope,
  reviewAuthor: controlledAuthor,
  onChangeReviewAuthor,
  reviewSearch: controlledSearch,
  onChangeReviewSearch,
  onClearReviewFilters,
  autoAdvance: controlledAutoAdvance,
  onChangeAutoAdvance,
  onOpenShortcutsHelp,
  onStepChange,
  filterFocusNonce = 0,
  width,
  exportInfo,
  onOpenExportModal,
  editorHasFocus = false,
  lawyerTasksProps,
}: InspectorPanelProps) {
  useLang(); // memo: re-render when the interface language changes
  const trackedChanges = useMemo(
    () => collapseCompanionParagraphMarks(rawTrackedChanges),
    [rawTrackedChanges],
  );
  const [uncontrolledScope, setUncontrolledScope] = useState<ReviewScope>('assistant');
  const [uncontrolledAuthor, setUncontrolledAuthor] = useState<string>('');
  const [uncontrolledSearch, setUncontrolledSearch] = useState<string>('');
  const [uncontrolledAutoAdvance, setUncontrolledAutoAdvance] = useState<boolean>(true);
  const [chosenAuditFilter, setAuditFilter] = useState<'all' | AuditCheckType>('all');
  // A document that is not in Polish has only the general checks, so there are no categories to choose from.
  const auditFilter = audit?.documentLanguage === 'other' ? 'all' : chosenAuditFilter;
  // null = follow the Hub report (it records whether the orphan-space check ran); boolean = user's pending choice.
  const [orphanSpacesChoice, setOrphanSpacesChoice] = useState<boolean | null>(null);
  const [filterDrawerOpen, setFilterDrawerOpen] = useState<boolean>(
    () => normalizeSearchQuery(controlledSearch ?? '').length > 0 || (controlledAuthor ?? '').length > 0,
  );
  const [panelMenuOpen, setPanelMenuOpen] = useState<boolean>(false);
  const [authorMenuOpen, setAuthorMenuOpen] = useState<boolean>(false);

  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const panelMenuRef = useRef<HTMLDivElement>(null);
  const authorMenuRef = useRef<HTMLDivElement>(null);
  const lastFocusNonceRef = useRef(filterFocusNonce);
  const pendingSearchFocusRef = useRef(false);

  useEffect(() => {
    if (filterFocusNonce === lastFocusNonceRef.current) return;
    lastFocusNonceRef.current = filterFocusNonce;
    pendingSearchFocusRef.current = true;
    setFilterDrawerOpen(true);
  }, [filterFocusNonce]);

  useEffect(() => {
    if (!authorMenuOpen && !panelMenuOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (authorMenuOpen && authorMenuRef.current && !authorMenuRef.current.contains(target)) {
        setAuthorMenuOpen(false);
      }
      if (panelMenuOpen && panelMenuRef.current && !panelMenuRef.current.contains(target)) {
        setPanelMenuOpen(false);
      }
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        setAuthorMenuOpen(false);
        setPanelMenuOpen(false);
      }
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [authorMenuOpen, panelMenuOpen]);

  const scope = controlledScope ?? uncontrolledScope;
  const author = controlledAuthor ?? uncontrolledAuthor;
  const search = controlledSearch ?? uncontrolledSearch;
  const autoAdvance = controlledAutoAdvance ?? uncontrolledAutoAdvance;

  const setScope = (next: ReviewScope) => {
    if (onChangeReviewScope) {
      onChangeReviewScope(next);
    } else {
      setUncontrolledScope(next);
      setUncontrolledAuthor('');
    }
  };

  const setAuthor = (next: string) => {
    if (onChangeReviewAuthor) {
      onChangeReviewAuthor(next);
    } else {
      setUncontrolledAuthor(next);
      if (next && next !== 'Asystent' && uncontrolledScope === 'assistant') {
        setUncontrolledScope('all');
      }
    }
  };

  const setSearch = (next: string) => {
    if (onChangeReviewSearch) {
      onChangeReviewSearch(next);
    } else {
      setUncontrolledSearch(next);
    }
  };

  const clearFilters = () => {
    if (onClearReviewFilters) {
      onClearReviewFilters();
    } else {
      setUncontrolledSearch('');
      setUncontrolledAuthor('');
    }
  };

  const setAutoAdvance = (next: boolean) => {
    if (onChangeAutoAdvance) {
      onChangeAutoAdvance(next);
    } else {
      setUncontrolledAutoAdvance(next);
    }
  };

  const ownAuthors = useMemo(
    () => new Set(['Asystent', ...(lawyerAuthor ? [lawyerAuthor] : []), ...(confirmedAuthorAliases ?? [])]),
    [lawyerAuthor, confirmedAuthorAliases],
  );

  const filterOpts = useMemo(
    () => ({ scope, author, query: search, ownAuthors }),
    [scope, author, search, ownAuthors],
  );

  const assistantChanges = trackedChanges.filter((c) => c.author === 'Asystent' && !c.approved);
  const eligibleAssistantIds = [...new Set(assistantChanges
    .filter((change) => !change.needsVerification && isChangeActionAvailable(change, 'accept'))
    .map((change) => change.changeId))];

  const reportIncludesOrphanSpaces = audit
    ? audit.includeOrphanSpaces ?? audit.findings.some((f) => f.ruleId === 'typography_orphans')
    : false;
  const auditIncludeOrphanSpaces = orphanSpacesChoice ?? reportIncludesOrphanSpaces;
  const auditView = useMemo(
    () => (audit ? withOrphanSpaceVisibility(audit, auditIncludeOrphanSpaces) : null),
    [audit, auditIncludeOrphanSpaces],
  );
  useEffect(() => {
    // A fresh report from the Hub is authoritative again.
    setOrphanSpacesChoice(null);
  }, [audit?.generatedAt]);
  const allAuditFindings = auditView?.findings ?? [];
  const attentionChangesCount = trackedChanges.filter(isChangeNeedsAttention).length;
  const attentionCommentsCount = comments.filter(isCommentNeedsAttention).length;
  const attentionAuditAll = allAuditFindings.filter(isAuditFindingNeedsAttention);
  const attentionTotalCount =
    attentionChangesCount + attentionCommentsCount + (lostInternalMarks?.length ?? 0);

  const availableAuthors = useMemo(
    () => collectReviewAuthors(trackedChanges, comments),
    [trackedChanges, comments],
  );
  const hasForeignAuthors = useMemo(
    () => availableAuthors.some((name) => !ownAuthors.has(name)),
    [availableAuthors, ownAuthors],
  );

  const visibleChanges = useMemo(
    () => orderChangesForVisualReview(filterTrackedChanges(trackedChanges, filterOpts)),
    [trackedChanges, filterOpts],
  );
  const visibleComments = useMemo(
    () => filterCommentThreads(comments, filterOpts),
    [comments, filterOpts],
  );

  const openComments = comments.filter((c) => !c.resolved);
  const hasTextOrAuthorFilter = normalizeSearchQuery(search).length > 0 || author.length > 0;
  const isFilterDrawerOpen = filterDrawerOpen;

  useEffect(() => {
    if (!isFilterDrawerOpen || !pendingSearchFocusRef.current) return;
    pendingSearchFocusRef.current = false;
    searchInputRef.current?.focus();
    searchInputRef.current?.select();
  }, [isFilterDrawerOpen, filterFocusNonce]);

  const activeChangeIndex = activeChangeId
    ? visibleChanges.findIndex((c) => c.changeId === activeChangeId)
    : -1;
  const activeChange = activeChangeIndex >= 0 ? visibleChanges[activeChangeIndex] : null;

  // Scroll the selected change card into view inside the panel whenever activeChangeId updates.
  useEffect(() => {
    if (activeTab !== 'changes' || !activeChangeId || !scrollContainerRef.current) return;
    const escaped =
      typeof CSS !== 'undefined' && typeof CSS.escape === 'function'
        ? CSS.escape(activeChangeId)
        : activeChangeId.replace(/["\\]/g, '\\$&');
    const card = scrollContainerRef.current.querySelector<HTMLElement>(`[data-change-id="${escaped}"]`);
    if (card && typeof card.scrollIntoView === 'function') {
      card.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    }
  }, [activeChangeId, activeTab, scope]);

  const visibleFindings = useMemo(
    () =>
      allAuditFindings.filter((f) =>
        auditFilter === 'all' ? true : f.category === auditFilter,
      ),
    [allAuditFindings, auditFilter],
  );

  const auditErrorCount = allAuditFindings.filter((f) => f.severity === 'error').length;
  const auditWarningCount = allAuditFindings.filter((f) => f.severity === 'warning').length;
  const auditActionableCount = attentionAuditAll.length;
  const auditInfoCount = Math.max(0, allAuditFindings.length - auditActionableCount);
  const actionablePreSendCount = attentionAuditAll.filter((f) => f.category === 'pre_send').length;

  // Remaining open changes of the lawyer's own (author or confirmed alias) are named honestly,
  // never as "changes of other authors".
  const remainingChangeOwnership = useMemo(() => {
    let foreign = 0;
    let own = 0;
    let ownBlocksClean = 0;
    for (const change of trackedChanges) {
      if (!ownAuthors.has(change.author)) foreign += 1;
      else {
        own += 1;
        if (isCleanExportBlockedByChange(change, lawyerAuthor ?? '', ownAuthors)) ownBlocksClean += 1;
      }
    }
    return { foreign, own, ownBlocksClean };
  }, [trackedChanges, lawyerAuthor, ownAuthors]);
  const cleanBlockedByChange = useMemo<CleanExportBlockKind | false>(() => {
    const { foreign, ownBlocksClean } = remainingChangeOwnership;
    if (foreign > 0 && ownBlocksClean > 0) return 'mixed';
    if (foreign > 0) return 'foreign';
    if (ownBlocksClean > 0) return 'own';
    return false;
  }, [remainingChangeOwnership]);
  const handoffExportNotices = useMemo(
    () => buildHandoffExportNotices(exportInfo, audit?.summary.openVerificationFlags, cleanBlockedByChange),
    [exportInfo, audit?.summary.openVerificationFlags, cleanBlockedByChange],
  );

  return (
    <aside
      aria-label={t('Panel zmian i audytu prawniczego')}
      data-testid="inspector-panel"
      style={width ? ({ '--inspector-width': `${width}px` } as CSSProperties) : undefined}
      className="inspector-pane shrink-0 bg-bar border-t md:border-t-0 md:border-l border-rule flex flex-col overflow-hidden"
    >
      <InspectorTabsHeader
        activeTab={activeTab}
        trackedChangesCount={trackedChanges.length}
        auditTotalCount={auditActionableCount}
        auditErrorCount={auditErrorCount}
        isFilterDrawerOpen={isFilterDrawerOpen}
        hasTextOrAuthorFilter={hasTextOrAuthorFilter}
        onToggleFilterDrawer={() => {
          if (isFilterDrawerOpen) {
            setFilterDrawerOpen(false);
          } else {
            pendingSearchFocusRef.current = true;
            setFilterDrawerOpen(true);
          }
        }}
        onRefreshAudit={() => onRunAudit({ includeOrphanSpaces: auditIncludeOrphanSpaces })}
        isAuditing={isAuditing}
        panelMenuRef={panelMenuRef}
        panelMenuOpen={panelMenuOpen}
        onTogglePanelMenu={() => setPanelMenuOpen((open) => !open)}
        autoAdvance={autoAdvance}
        onChangeAutoAdvance={setAutoAdvance}
        onOpenShortcutsHelp={onOpenShortcutsHelp}
        onClosePanelMenu={() => setPanelMenuOpen(false)}
        onClearFilters={clearFilters}
        onCloseFilterDrawer={() => setFilterDrawerOpen(false)}
        onChangeTab={onChangeTab}
      />

      {/* TAB 1: ZMIANY (Karty Co / Gdzie / Dlaczego) */}
      {activeTab === 'changes' && (
        <ChangesTab
          scope={scope}
          trackedChanges={trackedChanges}
          visibleChanges={visibleChanges}
          assistantChanges={assistantChanges}
          eligibleAssistantIds={eligibleAssistantIds}
          attentionTotalCount={attentionTotalCount}
          activeChangeId={activeChangeId}
          activeChangeIndex={activeChangeIndex}
          activeChange={activeChange}
          editorHasFocus={editorHasFocus}
          comments={comments}
          visibleComments={visibleComments}
          openCommentsCount={openComments.length}
          hasTextOrAuthorFilter={hasTextOrAuthorFilter}
          isFilterDrawerOpen={isFilterDrawerOpen}
          isAcceptingAllAi={isAcceptingAllAi}
          auditActionableCount={auditActionableCount}
          auditErrorCount={auditErrorCount}
          auditWarningCount={auditWarningCount}
          auditInfoCount={auditInfoCount}
          exportInfo={exportInfo}
          handoffExportNotices={handoffExportNotices}
          lostInternalMarks={lostInternalMarks}
          lawyerAuthor={lawyerAuthor}
          confirmedAuthorAliases={confirmedAuthorAliases}
          scrollContainerRef={scrollContainerRef}
          searchInputRef={searchInputRef}
          search={search}
          onSetSearch={setSearch}
          onCloseFilterDrawer={() => setFilterDrawerOpen(false)}
          authorMenuRef={authorMenuRef}
          author={author}
          authorMenuOpen={authorMenuOpen}
          onToggleAuthorMenu={() => setAuthorMenuOpen((open) => !open)}
          onCloseAuthorMenu={() => setAuthorMenuOpen(false)}
          availableAuthors={availableAuthors}
          hasForeignAuthors={hasForeignAuthors}
          onSetAuthor={setAuthor}
          onClearFilters={clearFilters}
          onSetScope={setScope}
          onOpenAuditFromHandoff={() => {
            setAuditFilter(actionablePreSendCount > 0 ? 'pre_send' : 'all');
            onChangeTab('audit');
          }}
          onOpenExportModal={onOpenExportModal}
          onStepChange={onStepChange}
          onJumpToAnchor={onJumpToAnchor}
          onAcceptChange={onAcceptChange}
          onRejectChange={onRejectChange}
          onAcceptAllAi={onAcceptAllAi}
          onResolveComment={onResolveComment}
          onReplyComment={onReplyComment}
          onDeleteAssistantThread={onDeleteAssistantThread}
          onSetCommentInternal={onSetCommentInternal}
          lawyerTasksProps={lawyerTasksProps}
        />
      )}

      {/* TAB 2: AUDYT PRAWNICZY (Deterministyczny, zero AI) */}
      {activeTab === 'audit' && (
        <AuditTab
          audit={auditView}
          allAuditFindings={allAuditFindings}
          visibleFindings={visibleFindings}
          auditFilter={auditFilter}
          onChangeAuditFilter={setAuditFilter}
          auditIncludeOrphanSpaces={auditIncludeOrphanSpaces}
          onChangeAuditIncludeOrphanSpaces={setOrphanSpacesChoice}
          onRunAudit={onRunAudit}
          onJumpToAnchor={onJumpToAnchor}
        />
      )}
    </aside>
  );
}

export const InspectorPanel = memo(InspectorPanelImpl);
