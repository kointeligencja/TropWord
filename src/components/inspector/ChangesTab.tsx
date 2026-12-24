import { useEffect, useMemo, useState, type RefObject } from 'react';
import { CheckCheck, ChevronDown, ChevronRight } from 'lucide-react';
import type { CommentThread, TrackedChangeSummary } from '../../core/types';
import {
  groupChangesByParagraph,
  isTechnicalChange,
  type ReviewScope,
} from '../review-flow';
import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import { ChangeCard } from './ChangeCard';
import { ParagraphChangeGroup } from './ParagraphChangeGroup';
import { CommentsSummary } from './CommentsSummary';
import { HandoffSteps } from './HandoffSteps';
import { LawyerTasksSection, type LawyerTasksSectionProps } from './LawyerTasksSection';
import { describeRemainingChanges, type ReviewHandoffExportInfo } from './inspector-format';
import { ScopeFilterRow, SearchFilterDrawer } from './InspectorTabsHeader';

interface ChangesTabProps {
  scope: ReviewScope;
  trackedChanges: TrackedChangeSummary[];
  visibleChanges: TrackedChangeSummary[];
  assistantChanges: TrackedChangeSummary[];
  eligibleAssistantIds: string[];
  attentionTotalCount: number;
  activeChangeId: string | null;
  activeChangeIndex: number;
  activeChange: TrackedChangeSummary | null;
  editorHasFocus: boolean;
  comments: CommentThread[];
  visibleComments: CommentThread[];
  openCommentsCount: number;
  hasTextOrAuthorFilter: boolean;
  isFilterDrawerOpen: boolean;
  isAcceptingAllAi: boolean;
  auditActionableCount: number;
  auditErrorCount: number;
  auditWarningCount: number;
  auditInfoCount: number;
  exportInfo?: ReviewHandoffExportInfo;
  handoffExportNotices: readonly string[];
  lostInternalMarks?: Array<{ stableId: string; preview: string }>;
  lawyerAuthor?: string;
  confirmedAuthorAliases?: readonly string[];
  scrollContainerRef: RefObject<HTMLDivElement | null>;
  // filter drawer
  searchInputRef: RefObject<HTMLInputElement | null>;
  search: string;
  onSetSearch: (query: string) => void;
  onCloseFilterDrawer: () => void;
  authorMenuRef: RefObject<HTMLDivElement | null>;
  author: string;
  authorMenuOpen: boolean;
  onToggleAuthorMenu: () => void;
  onCloseAuthorMenu: () => void;
  availableAuthors: readonly string[];
  hasForeignAuthors?: boolean;
  onSetAuthor: (author: string) => void;
  onClearFilters: () => void;
  onSetScope: (scope: ReviewScope) => void;
  onOpenAuditFromHandoff: () => void;
  onOpenExportModal?: () => void;
  onStepChange?: (direction: 'next' | 'prev') => void;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
  onAcceptAllAi: (changeIds: string[]) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  onReplyComment?: (commentId: string, body: string) => Promise<void | boolean>;
  onDeleteAssistantThread?: (comment: CommentThread) => void;
  onSetCommentInternal?: (commentId: string, internal: boolean) => void;
  lawyerTasksProps?: LawyerTasksSectionProps;
}

/** Changes tab body: scope row, filter drawer, paragraph-grouped change cards, folded technical changes, comments, bulk-accept footer. */
export function ChangesTab({
  scope,
  trackedChanges,
  visibleChanges,
  assistantChanges,
  eligibleAssistantIds,
  attentionTotalCount,
  activeChangeId,
  activeChangeIndex,
  activeChange,
  editorHasFocus,
  comments,
  visibleComments,
  openCommentsCount,
  hasTextOrAuthorFilter,
  isFilterDrawerOpen,
  isAcceptingAllAi,
  auditActionableCount,
  auditErrorCount,
  auditWarningCount,
  auditInfoCount,
  exportInfo,
  handoffExportNotices,
  lostInternalMarks,
  lawyerAuthor,
  confirmedAuthorAliases,
  scrollContainerRef,
  searchInputRef,
  search,
  onSetSearch,
  onCloseFilterDrawer,
  authorMenuRef,
  author,
  authorMenuOpen,
  onToggleAuthorMenu,
  onCloseAuthorMenu,
  availableAuthors,
  hasForeignAuthors = false,
  onSetAuthor,
  onClearFilters,
  onSetScope,
  onOpenAuditFromHandoff,
  onOpenExportModal,
  onStepChange,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
  onAcceptAllAi,
  onResolveComment,
  onReplyComment,
  onDeleteAssistantThread,
  onSetCommentInternal,
  lawyerTasksProps,
}: ChangesTabProps) {
  const anchorLabel = useAnchorLabeler();
  const [showTechnicalChanges, setShowTechnicalChanges] = useState(false);

  const { substantiveChanges, technicalChanges } = useMemo(() => {
    const substantive: TrackedChangeSummary[] = [];
    const technical: TrackedChangeSummary[] = [];
    for (const change of visibleChanges) {
      if (isTechnicalChange(change)) technical.push(change);
      else substantive.push(change);
    }
    return { substantiveChanges: substantive, technicalChanges: technical };
  }, [visibleChanges]);

  // Auto-expand the technical changes drawer if the lawyer clicks a technical revision on the page.
  useEffect(() => {
    if (!activeChangeId) return;
    if (technicalChanges.some((c) => c.changeId === activeChangeId)) {
      setShowTechnicalChanges(true);
    }
  }, [activeChangeId, technicalChanges]);

  const substantiveGroups = useMemo(
    () => groupChangesByParagraph(substantiveChanges),
    [substantiveChanges],
  );
  const technicalGroups = useMemo(
    () => groupChangesByParagraph(technicalChanges),
    [technicalChanges],
  );
  const technicalExpanded = showTechnicalChanges || substantiveChanges.length === 0;

  const ownRemainingCount = trackedChanges.filter(
    (change) =>
      change.author === 'Asystent' ||
      (Boolean(lawyerAuthor) && change.author === lawyerAuthor) ||
      Boolean(confirmedAuthorAliases?.includes(change.author)),
  ).length;

  const renderGroupList = (groups: ReturnType<typeof groupChangesByParagraph>) =>
    groups.map((group) =>
      group.changes.length === 1 ? (
        <ChangeCard
          key={group.changes[0].changeId}
          change={group.changes[0]}
          isSelected={activeChangeId === group.changes[0].changeId}
          editorHasFocus={editorHasFocus}
          onJumpToAnchor={onJumpToAnchor}
          onAcceptChange={onAcceptChange}
          onRejectChange={onRejectChange}
        />
      ) : (
        <ParagraphChangeGroup
          key={group.key}
          anchorId={group.anchorId}
          locationLabel={group.locationLabel}
          changes={group.changes}
          activeChangeId={activeChangeId}
          editorHasFocus={editorHasFocus}
          onJumpToAnchor={onJumpToAnchor}
          onAcceptChange={onAcceptChange}
          onRejectChange={onRejectChange}
        />
      ),
    );

  return (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          <ScopeFilterRow
            scope={scope}
            assistantCount={assistantChanges.length}
            attentionTotalCount={attentionTotalCount}
            trackedChangesCount={trackedChanges.length}
            visibleChangesCount={visibleChanges.length}
            activeChangeIndex={activeChangeIndex}
            onSetScope={onSetScope}
            onStepChange={onStepChange}
          />

          {/* Collapsible Filter Drawer (Search + Author) */}
          {isFilterDrawerOpen && (
            <SearchFilterDrawer
              searchInputRef={searchInputRef}
              search={search}
              onSetSearch={onSetSearch}
              onCloseDrawer={onCloseFilterDrawer}
              authorMenuRef={authorMenuRef}
              author={author}
              authorMenuOpen={authorMenuOpen}
              onToggleAuthorMenu={onToggleAuthorMenu}
              onCloseAuthorMenu={onCloseAuthorMenu}
              availableAuthors={availableAuthors}
              hasForeignAuthors={hasForeignAuthors}
              onSetAuthor={onSetAuthor}
              hasTextOrAuthorFilter={hasTextOrAuthorFilter}
              onClearFilters={onClearFilters}
            />
          )}

          {/* Screen-reader status for active change selection */}
          <div className="sr-only" aria-live="polite" aria-atomic="true">
            {activeChange
              ? `Wybrana zmiana ${activeChangeIndex + 1} z ${visibleChanges.length}: ${humanLocationLabel(activeChange.locationLabel, activeChange.anchorId, anchorLabel)}, ${activeChange.author}.`
              : ''}
          </div>


          <div ref={scrollContainerRef} className="flex-1 overflow-y-auto px-2.5 py-2 space-y-2">
            {/* Zadania dla Asystenta: renders null at 0 tasks & composer closed */}
            {lawyerTasksProps && <LawyerTasksSection key={lawyerTasksProps.docId} {...lawyerTasksProps} />}

            {/* Pinned lostInternalMarks alert at TOP of Changes stream so export blockers are never buried */}
            {lostInternalMarks && lostInternalMarks.length > 0 && onSetCommentInternal && (
              <div
                id="lost-internal-marks"
                role="alert"
                className="p-3 bg-gap-soft border border-gap-strong rounded-ui space-y-2 text-label"
              >
                <p className="font-medium text-gap flex items-start gap-2">
                  <span className="trop-dot bg-gap-dot mt-1.5" aria-hidden="true" />
                  <span>{`Nie znaleziono w pliku komentarzy oznaczonych jako wewnętrzne (liczba: ${lostInternalMarks.length}). Eksport dla drugiej strony jest zablokowany, dopóki nie zdejmiesz starego oznaczenia i nie oznaczysz komentarza jeszcze raz.`}</span>
                </p>
                {lostInternalMarks.map((mark) => (
                  <div key={mark.stableId} className="flex items-center justify-between gap-3">
                    <span className="text-muted truncate">{`„${mark.preview || '(bez tekstu)'}”`}</span>
                    <button
                      type="button"
                      onClick={() => onSetCommentInternal(mark.stableId, false)}
                      className="text-ink font-medium hover:underline shrink-0"
                    >
                      Zdejmij oznaczenie
                    </button>
                  </div>
                ))}
              </div>
            )}

            {visibleChanges.length === 0 ? (
              hasTextOrAuthorFilter ? (
                <div className="px-4 py-8 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    Brak zmian pasujących do filtrów
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    Zmień szukaną frazę albo wybór autora, aby zobaczyć pozostałe zmiany.
                  </p>
                  <button
                    type="button"
                    onClick={onClearFilters}
                    className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors"
                  >
                    Wyczyść filtry
                  </button>
                </div>
              ) : scope === 'assistant' || (scope === 'all' && trackedChanges.length === 0) ? (
                <HandoffSteps
                  trackedChangesCount={trackedChanges.length}
                  ownChangesCount={ownRemainingCount}
                  auditActionableCount={auditActionableCount}
                  auditErrorCount={auditErrorCount}
                  auditWarningCount={auditWarningCount}
                  auditInfoCount={auditInfoCount}
                  exportInfo={exportInfo}
                  handoffExportNotices={handoffExportNotices}
                  onShowAll={() => onSetScope('all')}
                  onOpenAudit={onOpenAuditFromHandoff}
                  onOpenExportModal={onOpenExportModal}
                />
              ) : scope === 'needs_attention' ? (
                <div className="px-4 py-10 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    Brak pozycji do sprawdzenia
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    Żadna zmiana ani komentarz nie ma otwartej flagi „do sprawdzenia” ani blokady zapisu.
                  </p>
                </div>
              ) : (
                <div className="px-4 py-10 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    {trackedChanges.length > 0 ? 'Brak otwartych zmian Asystenta' : 'Brak otwartych propozycji zmian'}
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    {trackedChanges.length > 0
                      ? describeRemainingChanges({ own: ownRemainingCount, foreign: trackedChanges.length - ownRemainingCount }).hint
                      : 'Wszystkie zmiany zostały rozstrzygnięte albo nowa propozycja jeszcze nie wpłynęła.'}
                  </p>
                </div>
              )
            ) : (
              <>
                {renderGroupList(substantiveGroups)}

                {technicalChanges.length > 0 && (
                  <div
                    data-testid="technical-changes-section"
                    className="pt-1 space-y-1.5"
                  >
                    <button
                      type="button"
                      data-testid="technical-changes-toggle"
                      aria-expanded={technicalExpanded}
                      onClick={() => setShowTechnicalChanges((open) => !open)}
                      className="w-full px-2.5 py-1.5 rounded-ui border border-rule bg-surface/65 hover:bg-surface text-meta text-muted flex items-center justify-between gap-2 transition-colors"
                    >
                      <span className="inline-flex items-center gap-1.5 min-w-0">
                        {technicalExpanded ? (
                          <ChevronDown className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                        ) : (
                          <ChevronRight className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                        )}
                        <span className="truncate font-medium text-ink">
                          Zmiany techniczne (spacje, znaki akapitu): {technicalChanges.length}
                        </span>
                      </span>
                      <span className="text-[11px] shrink-0">
                        {technicalExpanded ? 'Ukryj' : 'Pokaż'}
                      </span>
                    </button>
                    {technicalExpanded && (
                      <div className="space-y-1.5">
                        {renderGroupList(technicalGroups)}
                      </div>
                    )}
                  </div>
                )}
              </>
            )}

            {/* Open Comments Summary inside Changes tab */}
            {comments.length > 0 && (visibleComments.length > 0 || scope === 'all' || hasTextOrAuthorFilter) && (
              <CommentsSummary
                comments={comments}
                visibleComments={visibleComments}
                openCommentsCount={openCommentsCount}
                hasTextOrAuthorFilter={hasTextOrAuthorFilter}
                scope={scope}
                lawyerAuthor={lawyerAuthor}
                confirmedAuthorAliases={confirmedAuthorAliases}
                onJumpToAnchor={onJumpToAnchor}
                onResolveComment={onResolveComment}
                onReplyComment={onReplyComment}
                onDeleteAssistantThread={onDeleteAssistantThread}
                onSetCommentInternal={onSetCommentInternal}
              />
            )}
          </div>

          {/* Sticky bottom footer bar for Bulk Assistant Accept (rendered only when eligibleAssistantIds > 0) */}
          {eligibleAssistantIds.length > 0 && (
            <div
              data-testid="bulk-accept-footer"
              className="shrink-0 px-3 py-2 bg-bar border-t border-rule"
            >
              <button
                type="button"
                onClick={() => onAcceptAllAi(eligibleAssistantIds)}
                disabled={isAcceptingAllAi}
                title="Zmiany oznaczone jako „do sprawdzenia” rozstrzygnij osobno."
                className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-meta font-medium action-secondary transition-colors whitespace-nowrap"
              >
                <CheckCheck className="w-3.5 h-3.5 text-confirm shrink-0" aria-hidden="true" />
                <span>Przyjmij zmiany Asystenta ({eligibleAssistantIds.length})</span>
              </button>
              {assistantChanges.length > eligibleAssistantIds.length && (
                <p
                  data-testid="bulk-accept-caption"
                  className="mt-1 text-center text-[11px] leading-4 text-muted tabular-nums"
                >
                  {eligibleAssistantIds.length} z {assistantChanges.length} gotowych ·{' '}
                  {assistantChanges.length - eligibleAssistantIds.length} wymaga ręcznej decyzji
                </p>
              )}
            </div>
          )}
        </div>
  );
}
