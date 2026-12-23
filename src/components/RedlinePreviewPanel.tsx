import { humanAnchorLabel, humanLocationLabel } from './para-label';
/**
 * R6: Read-only right sidebar panel for `.redline.docx` preview.
 * Lists differences (tracked changes) and comments with click-to-jump and J/K navigation,
 * with strictly NO Accept / Reject / Resolve / Edit actions.
 */
import { type CSSProperties, useEffect, useMemo, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Eye,
  MessageSquare,
  Search,
  X,
} from 'lucide-react';
import type { CommentThread, TrackedChangeSummary } from '../core/types';
import { trackedChangePlaceholder } from '../core/legal-audit';
import { authorLabel, countText, t, tm } from '../i18n';

interface RedlinePreviewPanelProps {
  fileName: string;
  trackedChanges: TrackedChangeSummary[];
  comments: CommentThread[];
  activeChangeId: string | null;
  shortcutsDisabled?: boolean;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  /** Desktop panel width in px (resizable via splitter in App). */
  width?: number;
}

function isEditableElement(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  if (target.isContentEditable) return true;
  const tag = target.tagName;
  return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT';
}

export function redlineChangePlaceholder(change: TrackedChangeSummary): string | null {
  if (change.oldText || change.newText) return null;
  const base = trackedChangePlaceholder(change);
  if (base) return base;
  if (change.kind === 'insert_paragraph') {
    return t('Wstawienie nowego akapitu');
  }
  if (change.kind === 'edit') {
    return t('Zmiana znacznika akapitu lub formatowania');
  }
  return t('Usunięcie znacznika lub pustego fragmentu');
}

export function RedlinePreviewPanel({
  fileName,
  trackedChanges,
  comments,
  activeChangeId,
  shortcutsDisabled = false,
  onJumpToAnchor,
  width,
}: RedlinePreviewPanelProps) {
  const [search, setSearch] = useState('');
  const [authorFilter, setAuthorFilter] = useState('');

  const authors = useMemo(() => {
    const counts = new Map<string, number>();
    for (const ch of trackedChanges) {
      if (!ch.author) continue;
      counts.set(ch.author, (counts.get(ch.author) ?? 0) + 1);
    }
    return [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'pl'));
  }, [trackedChanges]);

  const visibleChanges = useMemo(() => {
    const q = search.trim().toLowerCase();
    return trackedChanges.filter((ch) => {
      if (authorFilter && ch.author !== authorFilter) return false;
      if (!q) return true;
      const hay = `${ch.author} ${ch.locationLabel} ${ch.oldText} ${ch.newText}`.toLowerCase();
      return hay.includes(q);
    });
  }, [trackedChanges, authorFilter, search]);

  const stepChange = (direction: 'next' | 'prev') => {
    if (visibleChanges.length === 0) return;
    const idx = activeChangeId ? visibleChanges.findIndex((c) => c.changeId === activeChangeId) : -1;
    const nextIdx =
      direction === 'next'
        ? idx < 0 || idx >= visibleChanges.length - 1
          ? 0
          : idx + 1
        : idx <= 0
          ? visibleChanges.length - 1
          : idx - 1;
    const target = visibleChanges[nextIdx];
    if (target) onJumpToAnchor(target.anchorId, target.changeId);
  };

  // J / K navigation across redline differences (never A / R / S — strictly read-only).
  useEffect(() => {
    if (shortcutsDisabled) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.metaKey || e.ctrlKey || e.altKey) return;
      if (isEditableElement(e.target)) return;
      const key = e.key.toLowerCase();
      if (key === 'j') {
        e.preventDefault();
        stepChange('next');
      } else if (key === 'k') {
        e.preventDefault();
        stepChange('prev');
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  });

  const activeIdx = activeChangeId ? visibleChanges.findIndex((c) => c.changeId === activeChangeId) : -1;

  return (
    <aside
      aria-label={t`Różnice w porównaniu ${fileName}`}
      data-testid="redline-preview-panel"
      style={width ? ({ '--inspector-width': `${width}px` } as CSSProperties) : undefined}
      className="inspector-pane shrink-0 bg-paper border-t md:border-t-0 md:border-l border-rule flex flex-col min-h-0 overflow-hidden"
    >
      <div className="px-4 py-3 border-b border-rule space-y-2.5 shrink-0">
        <div className="flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <Eye className="w-4 h-4 text-muted shrink-0" aria-hidden="true" />
            <h2 className="text-ui font-medium text-heading truncate">{t('Różnice w porównaniu')}</h2>
          </div>
          <span className="text-meta text-muted tabular-nums shrink-0">
            {countText(visibleChanges.length, 'różnica', 'różnice', 'różnic')}
          </span>
        </div>

        <div className="flex items-center gap-1.5">
          <div className="relative flex-1 min-w-0">
            <Search className="w-3.5 h-3.5 text-muted absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" aria-hidden="true" />
            <input
              type="search"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={t('Szukaj w różnicach…')}
              aria-label={t('Szukaj w różnicach porównania')}
              className="w-full pl-8 pr-7 py-1.5 text-label field"
            />
            {search && (
              <button
                type="button"
                onClick={() => setSearch('')}
                aria-label={t('Wyczyść szukanie')}
                className="absolute right-1.5 top-1/2 -translate-y-1/2 p-0.5 text-muted hover:text-ink rounded-ui"
              >
                <X className="w-3 h-3" aria-hidden="true" />
              </button>
            )}
          </div>

          <button
            type="button"
            disabled={visibleChanges.length === 0}
            onClick={() => stepChange('prev')}
            title={t('Poprzednia różnica (K)')}
            aria-label={t('Poprzednia różnica')}
            className="p-1.5 action-secondary disabled:opacity-40"
          >
            <ChevronLeft className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
          <button
            type="button"
            disabled={visibleChanges.length === 0}
            onClick={() => stepChange('next')}
            title={t('Następna różnica (J)')}
            aria-label={t('Następna różnica')}
            className="p-1.5 action-secondary disabled:opacity-40"
          >
            <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>

        {authors.length > 1 && (
          <div className="flex flex-wrap gap-1">
            <button
              type="button"
              onClick={() => setAuthorFilter('')}
              className={`px-2 py-0.5 text-meta rounded-ui border transition-colors ${
                authorFilter === ''
                  ? 'bg-selected text-ink border-edge font-medium'
                  : 'bg-surface text-muted border-rule hover:text-ink'
              }`}
            >{t('Wszyscy (')}{trackedChanges.length})
            </button>
            {authors.map(([author, count]) => (
              <button
                key={author}
                type="button"
                onClick={() => setAuthorFilter(author === authorFilter ? '' : author)}
                className={`px-2 py-0.5 text-meta rounded-ui border transition-colors truncate max-w-[180px] ${
                  authorFilter === author
                    ? 'bg-selected text-ink border-edge font-medium'
                    : 'bg-surface text-muted border-rule hover:text-ink'
                }`}
              >
                {authorLabel(author)} ({count})
              </button>
            ))}
          </div>
        )}

        {activeIdx >= 0 && (
          <div className="text-meta text-muted tabular-nums">
            {t`Wybrana różnica: ${activeIdx + 1} z ${visibleChanges.length} (skróty J / K)`}
          </div>
        )}
      </div>

      <div className="flex-1 min-h-0 overflow-y-auto p-3 space-y-2.5">
        {visibleChanges.length === 0 ? (
          <div className="p-4 bg-surface border border-rule rounded-ui text-label text-muted text-center">
            {trackedChanges.length === 0
              ? t('Plik porównania nie zawiera żadnych wykrytych różnic.')
              : t('Brak różnic pasujących do bieżącego filtra.')}
          </div>
        ) : (
          visibleChanges.map((change) => {
            const isSelected = change.changeId === activeChangeId;
            const placeholder = tm(redlineChangePlaceholder(change));
            return (
              <button
                key={change.changeId}
                type="button"
                data-testid="redline-change-card"
                data-change-id={change.changeId}
                onClick={() => onJumpToAnchor(change.anchorId, change.changeId)}
                className={`w-full text-left p-3 rounded-ui border transition-colors space-y-1.5 ${
                  isSelected
                    ? 'bg-selected border-edge'
                    : 'bg-card border-rule hover:bg-surface'
                }`}
              >
                <div className="flex items-center justify-between gap-2 text-meta text-muted">
                  <span className="font-medium text-ink truncate">{change.author || t('Porównanie')}</span>
                  <span className="font-mono shrink-0" title={humanLocationLabel(change.locationLabel, change.anchorId)} data-anchor-id={change.anchorId}>{humanLocationLabel(change.locationLabel, change.anchorId)}</span>
                </div>
                {change.oldText && (
                  <div className="text-label text-danger line-through break-words bg-danger-soft/60 px-2 py-1 rounded-ui">
                    {change.oldText}
                  </div>
                )}
                {change.newText && (
                  <div className="text-label text-confirm break-words bg-confirm-soft/60 px-2 py-1 rounded-ui">
                    {change.newText}
                  </div>
                )}
                {placeholder && (
                  <div className="text-label text-muted italic">{placeholder}</div>
                )}
              </button>
            );
          })
        )}

        {comments.length > 0 && (
          <div className="pt-3 mt-3 border-t border-rule space-y-2">
            <div className="flex items-center gap-1.5 text-label font-medium text-heading">
              <MessageSquare className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
              <span>{t`Komentarze w pliku (${comments.length})`}</span>
            </div>
            {comments.map((cm) => (
              <button
                key={cm.id}
                type="button"
                onClick={() => onJumpToAnchor(cm.anchorId)}
                className="w-full text-left p-2.5 rounded-ui border border-rule bg-surface hover:bg-selected/50 space-y-1 transition-colors"
              >
                <div className="flex items-center justify-between gap-2 text-meta text-muted">
                  <span className="font-medium text-ink truncate">{authorLabel(cm.author)}</span>
                  <span className="font-mono shrink-0" title={humanAnchorLabel(cm.anchorId)} data-anchor-id={cm.anchorId}>{humanAnchorLabel(cm.anchorId)}</span>
                </div>
                <p className="text-label text-ink break-words">{cm.body}</p>
              </button>
            ))}
          </div>
        )}
      </div>

      <div className="px-4 py-2.5 border-t border-rule bg-surface text-meta text-muted shrink-0">{t('Podgląd porównania tylko do odczytu — bez akceptowania, odrzucania i zapisu kopii roboczej.')}</div>
    </aside>
  );
}
