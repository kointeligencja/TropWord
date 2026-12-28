import type { RefObject } from 'react';
import {
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Keyboard,
  MoreHorizontal,
  RefreshCw,
  Search,
  X,
} from 'lucide-react';
import { FOREIGN_AUTHOR_FILTER, type ReviewScope } from '../review-flow';
import { authorLabel, t } from '../../i18n';

interface InspectorTabsHeaderProps {
  activeTab: 'changes' | 'audit';
  trackedChangesCount: number;
  auditTotalCount: number;
  auditErrorCount?: number;
  isFilterDrawerOpen: boolean;
  hasTextOrAuthorFilter: boolean;
  onToggleFilterDrawer: () => void;
  onRefreshAudit: () => void;
  isAuditing: boolean;
  panelMenuRef: RefObject<HTMLDivElement | null>;
  panelMenuOpen: boolean;
  onTogglePanelMenu: () => void;
  autoAdvance: boolean;
  onChangeAutoAdvance: (enabled: boolean) => void;
  onOpenShortcutsHelp?: () => void;
  onClosePanelMenu: () => void;
  onClearFilters: () => void;
  onCloseFilterDrawer: () => void;
  onChangeTab: (tab: 'changes' | 'audit') => void;
}

/** Row 1 (~40px): underline tabs + filter toggle / audit refresh + panel menu. */
export function InspectorTabsHeader({
  activeTab,
  trackedChangesCount,
  auditTotalCount,
  auditErrorCount = 0,
  isFilterDrawerOpen,
  hasTextOrAuthorFilter,
  onToggleFilterDrawer,
  onRefreshAudit,
  isAuditing,
  panelMenuRef,
  panelMenuOpen,
  onTogglePanelMenu,
  autoAdvance,
  onChangeAutoAdvance,
  onOpenShortcutsHelp,
  onClosePanelMenu,
  onClearFilters,
  onCloseFilterDrawer,
  onChangeTab,
}: InspectorTabsHeaderProps) {
  return (
      <div className="h-10 shrink-0 bg-bar border-b border-rule px-2.5 xl:px-3 flex items-center justify-between gap-1.5 xl:gap-2">
        <div
          role="tablist"
          aria-label={t('Zakładki inspektora')}
          className="flex items-center gap-2.5 xl:gap-3.5 h-full min-w-0 overflow-hidden"
        >
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'changes'}
            onClick={() => onChangeTab('changes')}
            className={`h-full -mb-px text-label font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 inline-flex items-center gap-1 ${
              activeTab === 'changes'
                ? 'border-heading text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            <span>{t('Zmiany')}</span>
            <span className="font-mono text-meta text-muted tabular-nums">
              ({trackedChangesCount})
            </span>
          </button>

          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'audit'}
            aria-label={t`Audyt prawniczy (${auditTotalCount})`}
            title={auditTotalCount > 0 ? t`Audyt prawniczy: ${auditTotalCount} do sprawdzenia` : t('Audyt prawniczy: brak błędów i uwag do oceny')}
            onClick={() => onChangeTab('audit')}
            className={`h-full -mb-px text-label font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 inline-flex items-center gap-1 ${
              activeTab === 'audit'
                ? 'border-heading text-heading'
                : 'border-transparent text-muted hover:text-ink'
            }`}
          >
            {auditTotalCount > 0 && (
              <span
                className={`w-1.5 h-1.5 rounded-full shrink-0 ${auditErrorCount > 0 ? 'bg-danger-dot' : 'bg-check-dot'}`}
                aria-hidden="true"
              />
            )}
            <span>{t('Audyt')}</span>
            <span className="font-mono text-meta text-muted tabular-nums">
              ({auditTotalCount})
            </span>
          </button>
        </div>

        <div className="flex items-center gap-0.5 shrink-0">
          {activeTab === 'changes' ? (
            <button
              type="button"
              data-testid="inspector-filter-toggle"
              aria-label={t('Szukaj i filtruj (/)')}
              aria-pressed={isFilterDrawerOpen}
              aria-expanded={isFilterDrawerOpen}
              title={
                !isFilterDrawerOpen && hasTextOrAuthorFilter
                  ? t('Aktywny filtr zmian — kliknij, aby rozwinąć (/)')
                  : t('Szukaj i filtruj zmiany (/)')
              }
              onClick={onToggleFilterDrawer}
              className={`relative inline-flex items-center justify-center w-7 h-7 action-ghost transition-colors ${
                !isFilterDrawerOpen && hasTextOrAuthorFilter ? 'bg-check-soft/75 text-heading' : ''
              }`}
            >
              <Search className="w-3.5 h-3.5" aria-hidden="true" />
              {hasTextOrAuthorFilter && (
                <span
                  data-testid="inspector-filter-active-dot"
                  className="absolute top-1 right-1 w-1.5 h-1.5 rounded-full bg-check-dot"
                  aria-hidden="true"
                />
              )}
            </button>
          ) : (
            <button
              type="button"
              onClick={onRefreshAudit}
              disabled={isAuditing}
              aria-label={t('Uruchom audyt')}
              title={t('Uruchom ponownie lokalny audyt deterministyczny')}
              className="inline-flex items-center justify-center gap-1 w-7 h-7 xl:w-auto xl:px-2 text-meta font-medium action-ghost transition-colors whitespace-nowrap shrink-0"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 xl:w-3 xl:h-3 shrink-0 ${isAuditing ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span className="hidden xl:inline">{t('Odśwież')}</span>
            </button>
          )}

          {/* Panel options overflow menu (⋯) */}
          <div ref={panelMenuRef} className="relative">
            <button
              type="button"
              data-testid="inspector-more-btn"
              aria-label={t('Opcje panelu')}
              aria-haspopup="menu"
              aria-expanded={panelMenuOpen}
              title={t('Opcje panelu i skróty')}
              onClick={onTogglePanelMenu}
              className={`inline-flex items-center justify-center w-7 h-7 action-ghost transition-colors ${
                panelMenuOpen ? 'bg-selected text-heading' : ''
              }`}
            >
              <MoreHorizontal className="w-3.5 h-3.5" aria-hidden="true" />
            </button>

            {panelMenuOpen && (
              <div
                role="menu"
                aria-label={t('Opcje panelu zmian')}
                className="absolute right-0 mt-1.5 w-64 bg-card border border-edge rounded-[12px] shadow-dialog p-1 z-40"
              >
                <label className="w-full px-2.5 py-1.5 rounded-ui text-meta text-ink hover:bg-surface flex items-center gap-2 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={autoAdvance}
                    onChange={(e) => onChangeAutoAdvance(e.target.checked)}
                    data-testid="auto-advance-toggle"
                    className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                  />
                  <span>{t('Po decyzji przejdź do następnej')}</span>
                </label>

                {onOpenShortcutsHelp && (
                  <button
                    type="button"
                    role="menuitem"
                    data-testid="shortcuts-help-trigger"
                    onClick={() => {
                      onClosePanelMenu();
                      onOpenShortcutsHelp();
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-ui text-meta text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors"
                  >
                    <span className="inline-flex items-center gap-2 min-w-0">
                      <Keyboard className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                      <span>{t('Skróty klawiaturowe')}</span>
                    </span>
                    <kbd className="font-mono text-[11px] text-muted bg-surface px-1.5 py-0.5 rounded-ui shrink-0">
                      ?
                    </kbd>
                  </button>
                )}

                {hasTextOrAuthorFilter && (
                  <>
                    <div className="my-1 border-t border-rule" role="separator" />
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        onClearFilters();
                        onCloseFilterDrawer();
                        onClosePanelMenu();
                      }}
                      className="w-full text-left px-2.5 py-1.5 rounded-ui text-meta text-danger hover:bg-danger-soft transition-colors"
                    >{t('Wyczyść filtry')}</button>
                  </>
                )}
              </div>
            )}
          </div>
        </div>
      </div>
  );
}

interface ScopeFilterRowProps {
  scope: ReviewScope;
  assistantCount: number;
  attentionTotalCount: number;
  trackedChangesCount: number;
  visibleChangesCount: number;
  activeChangeIndex: number;
  onSetScope: (scope: ReviewScope) => void;
  onStepChange?: (direction: 'next' | 'prev') => void;
}

/** Row 2 (~40px): scope pills + right-aligned < 1 / N > stepper. */
export function ScopeFilterRow({
  scope,
  assistantCount,
  attentionTotalCount,
  trackedChangesCount,
  visibleChangesCount,
  activeChangeIndex,
  onSetScope,
  onStepChange,
}: ScopeFilterRowProps) {
  return (
          <div className="shrink-0 px-2.5 xl:px-3 py-1.5 bg-bar border-b border-rule flex flex-wrap items-center justify-between gap-x-1.5 gap-y-1">
            <div
              role="group"
              aria-label={t('Zakres przeglądu')}
              className="inline-flex flex-nowrap items-center gap-0.5 p-0.5 bg-surface rounded-ui max-w-full shrink-0"
            >
              <button
                type="button"
                aria-pressed={scope === 'assistant'}
                aria-label={t`Asystent (${assistantCount})`}
                onClick={() => onSetScope('assistant')}
                className={`px-1.5 py-0.5 text-[10.5px] xl:text-[11px] leading-4 font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 tabular-nums ${
                  scope === 'assistant'
                    ? 'bg-paper text-heading'
                    : 'text-muted hover:text-ink'
                }`}
              >
                {assistantCount > 0 && (
                  <span className="w-1.5 h-1.5 rounded-full bg-check-dot shrink-0" aria-hidden="true" />
                )}
                <span>{t('Asystent')}</span>
                <span className="opacity-75">{assistantCount}</span>
              </button>
              <button
                type="button"
                aria-pressed={scope === 'needs_attention'}
                aria-label={t`Do sprawdzenia (${attentionTotalCount})`}
                title={t`Do sprawdzenia: zmiany i komentarze z otwartą flagą lub blokadą (${attentionTotalCount})`}
                onClick={() => onSetScope('needs_attention')}
                data-testid="filter-needs-attention"
                className={`px-1.5 py-0.5 text-[10.5px] xl:text-[11px] leading-4 font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 tabular-nums ${
                  scope === 'needs_attention'
                    ? 'bg-paper text-heading'
                    : 'text-muted hover:text-ink'
                }`}
              >
                {attentionTotalCount > 0 && (
                  <span className="w-1.5 h-1.5 rounded-full bg-check-dot shrink-0" aria-hidden="true" />
                )}
                <span>{t('Uwaga')}</span>
                <span className="opacity-75">{attentionTotalCount}</span>
              </button>
              <button
                type="button"
                aria-pressed={scope === 'all'}
                aria-label={t`Wszystkie (${trackedChangesCount})`}
                onClick={() => onSetScope('all')}
                className={`px-1.5 py-0.5 text-[10.5px] xl:text-[11px] leading-4 font-medium rounded-ui transition-colors whitespace-nowrap inline-flex items-center gap-1 tabular-nums ${
                  scope === 'all'
                    ? 'bg-paper text-heading'
                    : 'text-muted hover:text-ink'
                }`}
              >
                <span>{t('Wszystkie')}</span>
                <span className="opacity-75">{trackedChangesCount}</span>
              </button>
            </div>

            {visibleChangesCount > 0 && (
              <div className="inline-flex items-center gap-0.5 shrink-0 ml-auto">
                {onStepChange && (
                  <button
                    type="button"
                    onClick={() => onStepChange('prev')}
                    aria-label={t('Poprzednia zmiana (K)')}
                    title={t('Poprzednia zmiana (K)')}
                    className="p-0.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
                  >
                    <ChevronLeft className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
                <span
                  data-testid="active-change-counter"
                  className="font-mono text-[11px] text-muted tabular-nums whitespace-nowrap px-0.5"
                >
                  {activeChangeIndex >= 0 ? `${activeChangeIndex + 1} / ${visibleChangesCount}` : `0 / ${visibleChangesCount}`}
                </span>
                {onStepChange && (
                  <button
                    type="button"
                    onClick={() => onStepChange('next')}
                    aria-label={t('Następna zmiana (J)')}
                    title={t('Następna zmiana (J)')}
                    className="p-0.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
                  >
                    <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>
            )}
          </div>
  );
}

interface SearchFilterDrawerProps {
  searchInputRef: RefObject<HTMLInputElement | null>;
  search: string;
  onSetSearch: (query: string) => void;
  onCloseDrawer: () => void;
  authorMenuRef: RefObject<HTMLDivElement | null>;
  author: string;
  authorMenuOpen: boolean;
  onToggleAuthorMenu: () => void;
  onCloseAuthorMenu: () => void;
  availableAuthors: readonly string[];
  hasForeignAuthors?: boolean;
  onSetAuthor: (author: string) => void;
  hasTextOrAuthorFilter: boolean;
  onClearFilters: () => void;
}

/** Collapsible filter drawer (search + author). */
export function SearchFilterDrawer({
  searchInputRef,
  search,
  onSetSearch,
  onCloseDrawer,
  authorMenuRef,
  author,
  authorMenuOpen,
  onToggleAuthorMenu,
  onCloseAuthorMenu,
  availableAuthors,
  hasForeignAuthors = false,
  onSetAuthor,
  hasTextOrAuthorFilter,
  onClearFilters,
}: SearchFilterDrawerProps) {
  return (
            <div
              data-testid="inspector-filter-drawer"
              className="shrink-0 px-3 py-2 bg-chrome/60 border-b border-rule space-y-1.5"
            >
              <div className="relative">
                <Search
                  className="w-3.5 h-3.5 text-muted pointer-events-none absolute left-2.5 top-1/2 -translate-y-1/2"
                  aria-hidden="true"
                />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={search}
                  onChange={(e) => onSetSearch(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Escape') {
                      e.preventDefault();
                      e.stopPropagation();
                      onCloseDrawer();
                    }
                  }}
                  placeholder={t('Szukaj w zmianach i komentarzach…')}
                  aria-label={t('Szukaj w zmianach i komentarzach')}
                  data-testid="review-search-input"
                  className="field w-full pl-8 pr-7 py-1 text-meta"
                />
                {search && (
                  <button
                    type="button"
                    onClick={() => onSetSearch('')}
                    aria-label={t('Wyczyść wyszukiwanie')}
                    className="p-0.5 text-muted hover:text-ink rounded-ui absolute right-1.5 top-1/2 -translate-y-1/2"
                  >
                    <X className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>

              <div className="flex items-center gap-1.5">
                <div ref={authorMenuRef} className="relative flex-1 min-w-0">
                  <button
                    type="button"
                    onClick={() => onToggleAuthorMenu()}
                    aria-label={t('Filtruj według autora')}
                    aria-haspopup="menu"
                    aria-expanded={authorMenuOpen}
                    data-testid="review-author-filter"
                    className="field w-full px-2 py-1 text-meta flex items-center justify-between gap-1.5 text-left"
                  >
                    <span className="truncate">
                      {author === FOREIGN_AUTHOR_FILTER
                        ? t('Inni autorzy (druga strona)')
                        : author || t('Wszyscy autorzy')}
                    </span>
                    <ChevronDown className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                  </button>
                  {authorMenuOpen && (
                    <div
                      role="menu"
                      aria-label={t('Wybierz autora')}
                      className="absolute left-0 right-0 mt-1 z-30 bg-card border border-edge rounded-[12px] shadow-dialog py-1 max-h-48 overflow-y-auto"
                    >
                      <button
                        type="button"
                        role="menuitemradio"
                        aria-checked={author === ''}
                        onClick={() => {
                          onSetAuthor('');
                          onCloseAuthorMenu();
                        }}
                        className={`w-full px-2.5 py-1.5 text-left text-meta flex items-center justify-between gap-2 transition-colors ${
                          author === '' ? 'bg-selected text-ink font-medium' : 'text-ink hover:bg-surface'
                        }`}
                      >
                        <span className="truncate">{t('Wszyscy autorzy')}</span>
                        {author === '' && <Check className="w-3.5 h-3.5 shrink-0 text-ink" aria-hidden="true" />}
                      </button>
                      {hasForeignAuthors && (
                        <button
                          type="button"
                          role="menuitemradio"
                          aria-checked={author === FOREIGN_AUTHOR_FILTER}
                          onClick={() => {
                            onSetAuthor(FOREIGN_AUTHOR_FILTER);
                            onCloseAuthorMenu();
                          }}
                          className={`w-full px-2.5 py-1.5 text-left text-meta flex items-center justify-between gap-2 transition-colors ${
                            author === FOREIGN_AUTHOR_FILTER ? 'bg-selected text-ink font-medium' : 'text-ink hover:bg-surface'
                          }`}
                        >
                          <span className="truncate">{t('Inni autorzy (druga strona)')}</span>
                          {author === FOREIGN_AUTHOR_FILTER && <Check className="w-3.5 h-3.5 shrink-0 text-ink" aria-hidden="true" />}
                        </button>
                      )}
                      {availableAuthors.map((name) => (
                        <button
                          key={name}
                          type="button"
                          role="menuitemradio"
                          aria-checked={author === name}
                          onClick={() => {
                            onSetAuthor(name);
                            onCloseAuthorMenu();
                          }}
                          className={`w-full px-2.5 py-1.5 text-left text-meta flex items-center justify-between gap-2 transition-colors ${
                            author === name ? 'bg-selected text-ink font-medium' : 'text-ink hover:bg-surface'
                          }`}
                        >
                          <span className="truncate">{authorLabel(name)}</span>
                          {author === name && <Check className="w-3.5 h-3.5 shrink-0 text-ink" aria-hidden="true" />}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                {hasTextOrAuthorFilter && (
                  <button
                    type="button"
                    onClick={() => {
                      onClearFilters();
                      onCloseDrawer();
                    }}
                    className="px-2 py-1 text-meta text-muted hover:text-ink hover:bg-selected rounded-ui shrink-0 transition-colors"
                  >{t('Wyczyść')}</button>
                )}
              </div>
            </div>
  );
}
