import { useEffect, useMemo, useRef, useState } from 'react';
import { Command, Search, X } from 'lucide-react';
import { t } from '../i18n';
import { focusIsFree, handOffFocus } from './useModalFocus';

export interface CommandPaletteItem {
  id: string;
  label: string;
  description?: string;
  shortcut?: string;
  keywords?: string;
  disabled?: boolean;
  active?: boolean;
  /** The command opens a window, which takes the keyboard focus over from the palette. */
  opensWindow?: boolean;
  onSelect: () => void;
}

interface CommandPaletteModalProps {
  items: CommandPaletteItem[];
  onClose: () => void;
}

function normalizeQuery(value: string): string {
  return value.trim().toLocaleLowerCase('pl');
}

export function filterCommandPaletteItems(
  items: readonly CommandPaletteItem[],
  query: string,
): CommandPaletteItem[] {
  const needle = normalizeQuery(query);
  if (!needle) return [...items];
  const tokens = needle.split(/\s+/).filter(Boolean);
  return items.filter((item) => {
    const haystack = `${item.label} ${item.description ?? ''} ${item.keywords ?? ''} ${item.shortcut ?? ''}`.toLocaleLowerCase('pl');
    return tokens.every((token) => haystack.includes(token));
  });
}

export function CommandPaletteModal({ items, onClose }: CommandPaletteModalProps) {
  const [query, setQuery] = useState('');
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);
  const nextWindow = useRef(false);

  const filtered = useMemo(() => filterCommandPaletteItems(items, query), [items, query]);

  useEffect(() => {
    setActiveIndex(0);
  }, [query]);

  useEffect(() => {
    const previouslyFocused = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    inputRef.current?.focus();
    return () => {
      if (nextWindow.current) handOffFocus(previouslyFocused);
      // A command that moved the focus itself (a task field, the search field) keeps it.
      else if (focusIsFree()) previouslyFocused?.focus?.();
    };
  }, []);

  const executeItem = (item: CommandPaletteItem | undefined) => {
    if (!item || item.disabled) return;
    nextWindow.current = Boolean(item.opensWindow);
    onClose();
    item.onSelect();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={t('Paleta poleceń')}
      data-testid="command-palette-modal"
      className="fixed inset-0 z-50 bg-scrim flex items-start justify-center pt-[14vh] p-4"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="w-full max-w-lg bg-card border border-rule rounded-[12px] shadow-dialog overflow-hidden">
        <div className="px-3.5 py-2.5 border-b border-rule flex items-center gap-2.5">
          <Search className="w-4 h-4 text-muted shrink-0" aria-hidden="true" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Escape') {
                e.preventDefault();
                e.stopPropagation();
                onClose();
                return;
              }
              if (filtered.length === 0) return;
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setActiveIndex((idx) => (idx + 1) % filtered.length);
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                setActiveIndex((idx) => (idx - 1 + filtered.length) % filtered.length);
              } else if (e.key === 'Enter') {
                e.preventDefault();
                executeItem(filtered[activeIndex] ?? filtered[0]);
              }
            }}
            placeholder={t('Wpisz polecenie lub szukaj akcji…')}
            aria-label={t('Szukaj polecenia')}
            data-testid="command-palette-input"
            className="flex-1 min-w-0 bg-transparent text-ui text-ink placeholder:text-muted focus:outline-none"
          />
          {query && (
            <button
              type="button"
              onClick={() => setQuery('')}
              aria-label={t('Wyczyść szukanie poleceń')}
              className="p-1 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
            >
              <X className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          )}
          <kbd className="hidden sm:inline-flex items-center px-1.5 py-0.5 font-mono text-[11px] text-muted bg-surface border border-rule rounded-ui shrink-0">
            Esc
          </kbd>
        </div>

        <div
          role="listbox"
          aria-label={t('Lista poleceń')}
          className="max-h-80 overflow-y-auto p-1.5 space-y-0.5"
        >
          {filtered.length === 0 ? (
            <div className="px-4 py-8 text-center text-label text-muted">{t('Brak poleceń pasujących do „')}{query}”.
            </div>
          ) : (
            filtered.map((item, idx) => {
              const isHighlighted = idx === activeIndex;
              return (
                <button
                  key={item.id}
                  type="button"
                  role="option"
                  aria-selected={isHighlighted}
                  disabled={item.disabled}
                  data-command-id={item.id}
                  onMouseEnter={() => setActiveIndex(idx)}
                  onClick={() => executeItem(item)}
                  className={`w-full text-left px-3 py-2 rounded-ui flex items-center justify-between gap-3 transition-colors disabled:opacity-45 disabled:cursor-not-allowed ${
                    isHighlighted ? 'bg-selected text-heading' : 'text-ink hover:bg-surface'
                  }`}
                >
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center gap-2">
                      <span className="text-label font-medium truncate">{item.label}</span>
                      {item.active && (
                        <span className="text-[11px] px-1.5 py-0.25 rounded-full bg-check-soft text-check font-medium shrink-0">{t('włączone')}</span>
                      )}
                    </div>
                    {item.description && (
                      <p className="text-meta text-muted truncate">{item.description}</p>
                    )}
                  </div>
                  {item.shortcut && (
                    <kbd className="inline-flex items-center justify-center px-1.5 py-0.5 font-mono text-[11px] text-muted bg-surface border border-rule rounded-ui shrink-0">
                      {item.shortcut}
                    </kbd>
                  )}
                </button>
              );
            })
          )}
        </div>

        <div className="px-3.5 py-2 bg-bar border-t border-rule flex items-center justify-between text-[11px] text-muted">
          <span className="inline-flex items-center gap-1.5">
            <Command className="w-3 h-3" aria-hidden="true" />
            <span>{t('Szybkie polecenia TropWord')}</span>
          </span>
          <span className="font-mono">{t('↑↓ wybierz · Enter uruchom')}</span>
        </div>
      </div>
    </div>
  );
}
