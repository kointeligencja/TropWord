import { LanguageSwitch } from './LanguageSwitch';
import { memo, useEffect, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  Command,
  Download,
  FileText,
  GitCompareArrows,
  Keyboard,
  ListTree,
  MoreHorizontal,
  PanelRightClose,
  PanelRightOpen,
  Plug,
  Save,
  SunMoon,
} from 'lucide-react';
import type { WorkMode } from '../core/types';
import type { SaveStatus } from './folio-sync';
import { lightLogoDataUri, logoDataUri, logoDimensions } from '../brand';
import { isDarkThemeActive, themeToggleLabel, toggleThemePreference } from '../theme';
import { msg, t, useLang } from '../i18n';

export interface FolioSyncBannerState {
  status: SaveStatus;
  holding: boolean;
  installing: boolean;
  switching: boolean;
}

const HOLDING_MESSAGE = msg('Wczytywanie zmian Asystenta… To, co teraz wpiszesz, pojawi się w tekście zaraz po wczytaniu.');

interface TopBarProps {
  fileName: string;
  mode: WorkMode;
  wsConnected: boolean;
  folioSync?: FolioSyncBannerState | null;
  /** QA R2 NEW-3: true when the restarted hub has no active session for the shown document (never show green "Zapisano"). */
  hubSessionLost?: boolean;
  isSaving: boolean;
  isComparing?: boolean;
  isRedlinePreview?: boolean;
  outlineOpen?: boolean;
  formattingOpen?: boolean;
  sidebarOpen: boolean;
  openChangeCount?: number;
  isDarkTheme?: boolean;
  onOpenDocPicker: () => void;
  onChangeMode: (mode: WorkMode) => void;
  onToggleOutline?: () => void;
  onToggleFormatting?: () => void;
  onOpenMcpModal: () => void;
  onOpenCompareModal?: () => void;
  onSaveWorkingCopy: () => void;
  onOpenExportModal: () => void;
  onOpenCommandPalette?: () => void;
  onOpenShortcutsHelp?: () => void;
  onToggleTheme?: () => void;
  onToggleSidebar: () => void;
}

function describeSyncState(sync: FolioSyncBannerState): {
  calmSaved: boolean;
  dotClass: string;
  label: string;
} {
  if (sync.switching) {
    return {
      calmSaved: false,
      dotClass: 'bg-check-dot',
      label: t('Przełączanie dokumentu… (w tym czasie okno nie przyjmuje wpisywania)'),
    };
  }
  if (sync.holding) {
    return {
      calmSaved: false,
      dotClass: 'bg-check-dot',
      label: t(HOLDING_MESSAGE),
    };
  }
  if (sync.installing) {
    return {
      calmSaved: false,
      dotClass: 'bg-check-dot',
      label: t('Wczytywanie zmian Asystenta… (w tym czasie okno nie przyjmuje wpisywania)'),
    };
  }
  if (sync.status === 'saving') {
    return {
      calmSaved: false,
      dotClass: 'bg-check-dot',
      label: t('Zapisywanie poprawek w Hubie…'),
    };
  }
  if (sync.status === 'failed') {
    return {
      calmSaved: false,
      dotClass: 'bg-danger-dot',
      label: t('Nie zapisano poprawek w Hubie (Hub nie odpowiedział albo zwrócił błąd). Treść jest w oknie; ponawiam zapis…'),
    };
  }
  if (sync.status === 'dirty') {
    return {
      calmSaved: false,
      dotClass: 'bg-check-dot',
      label: t('Niezapisane poprawki'),
    };
  }
  return {
    calmSaved: true,
    dotClass: 'bg-confirm-dot',
    label: t('Poprawki zapisane w Hubie'),
  };
}

function TopBarImpl({
  fileName,
  mode,
  wsConnected,
  folioSync = null,
  hubSessionLost = false,
  isSaving,
  isComparing = false,
  isRedlinePreview = false,
  outlineOpen = false,
  formattingOpen = false,
  sidebarOpen,
  openChangeCount = 0,
  isDarkTheme,
  onOpenDocPicker,
  onChangeMode,
  onToggleOutline,
  onToggleFormatting,
  onOpenMcpModal,
  onOpenCompareModal,
  onSaveWorkingCopy,
  onOpenExportModal,
  onOpenCommandPalette,
  onOpenShortcutsHelp,
  onToggleTheme,
  onToggleSidebar,
}: TopBarProps) {
  useLang(); // memo: re-render when the interface language changes
  const [modeMenuOpen, setModeMenuOpen] = useState(false);
  const [moreMenuOpen, setMoreMenuOpen] = useState(false);
  const [localDarkTheme, setLocalDarkTheme] = useState<boolean>(() => isDarkThemeActive());
  const modeMenuRef = useRef<HTMLDivElement>(null);
  const moreMenuRef = useRef<HTMLDivElement>(null);

  const darkActive = isDarkTheme ?? localDarkTheme;
  const themeLabel = themeToggleLabel(darkActive);
  const handleThemeToggle = () => {
    if (onToggleTheme) {
      onToggleTheme();
    } else {
      const next = toggleThemePreference();
      setLocalDarkTheme(next === 'dark');
    }
  };

  useEffect(() => {
    if (!modeMenuOpen && !moreMenuOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (modeMenuOpen && modeMenuRef.current && !modeMenuRef.current.contains(target)) {
        setModeMenuOpen(false);
      }
      if (moreMenuOpen && moreMenuRef.current && !moreMenuRef.current.contains(target)) {
        setMoreMenuOpen(false);
      }
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        setModeMenuOpen(false);
        setMoreMenuOpen(false);
      }
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [modeMenuOpen, moreMenuOpen]);

  const syncInfo = !isRedlinePreview && hubSessionLost
    ? {
        calmSaved: false,
        dotClass: 'bg-danger-dot',
        label: t('Brak sesji w Hubie'),
      }
    : !isRedlinePreview && folioSync
      ? (!wsConnected && folioSync.status === 'saved' && !folioSync.holding && !folioSync.installing && !folioSync.switching
          ? {
              calmSaved: false,
              dotClass: 'bg-check-dot',
              label: t('Brak połączenia z Hubem…'),
            }
          : describeSyncState(folioSync))
      : null;
  const syncTooltip = !isRedlinePreview && hubSessionLost
    ? t('Hub TropWord został zrestartowany i nie ma otwartej sesji tego dokumentu.')
    : syncInfo
      ? `${wsConnected ? t('Połączenie lokalne aktywne') : t('Łączenie z lokalnym Hubem…')} · ${syncInfo.label}`
      : wsConnected
        ? t('Połączenie lokalne aktywne')
        : t('Łączenie z lokalnym Hubem…');

  return (
    <header className="relative h-12 shrink-0 bg-bar border-b border-rule px-3 lg:px-4 flex flex-nowrap items-center justify-between gap-2 z-40">
      {/* Left zone: Brand / Document switcher · Unified quiet sync status · Compact Work Mode pill */}
      <div className="flex items-center gap-1.5 min-w-0 flex-1 justify-start">
        <span className="hidden md:inline-flex items-center shrink-0 select-none">
          <img
            src={logoDataUri}
            alt="TropWord"
            width={Math.round(logoDimensions.width / 4)}
            height={24}
            className="tropword-logo tropword-logo-day"
          />
          <img
            src={lightLogoDataUri}
            alt="TropWord"
            width={Math.round(logoDimensions.width / 4)}
            height={24}
            className="tropword-logo tropword-logo-night"
          />
        </span>
        <span className="hidden lg:inline text-control/70 select-none shrink-0" aria-hidden="true">
          /
        </span>
        <button
          type="button"
          onClick={onOpenDocPicker}
          className="inline-flex items-center gap-1.5 h-8 px-1.5 lg:px-2 rounded-ui text-label font-medium text-ink hover:bg-selected transition-colors min-w-[72px] sm:min-w-[96px] lg:min-w-[130px] max-w-[220px] lg:max-w-[240px] xl:max-w-[280px]"
          title={t`Zmień lub wgraj plik .docx (otwarty: ${fileName})`}
        >
          <FileText className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
          <span className="truncate">{fileName}</span>
          <ChevronDown className="w-3.5 h-3.5 text-control shrink-0" aria-hidden="true" />
        </button>

        {/* Unified live status slot */}
        {!isRedlinePreview && syncInfo ? (
          <span
            data-testid="folio-save-status"
            aria-live="polite"
            title={syncTooltip}
            className={`hidden sm:inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full text-meta text-muted whitespace-nowrap ${
              syncInfo.calmSaved ? 'shrink-0' : 'min-w-0'
            }`}
          >
            <span
              className={`trop-dot ${!wsConnected && syncInfo.calmSaved ? 'bg-check-dot' : syncInfo.dotClass}`}
              aria-hidden="true"
            />
            {syncInfo.calmSaved ? (
              <>
                <span aria-hidden="true">{t('Zapisano')}</span>
                <span className="sr-only">{t('Poprawki zapisane w Hubie')}</span>
              </>
            ) : (
              <span
                className={`truncate max-w-[170px] xl:max-w-[260px] ${
                  hubSessionLost || folioSync?.status === 'failed' ? 'text-danger font-medium' : 'text-ink'
                }`}
              >
                {syncInfo.label}
              </span>
            )}
          </span>
        ) : !isRedlinePreview ? (
          <span
            title={syncTooltip}
            className="hidden md:inline-flex items-center gap-1.5 px-1.5 py-0.5 rounded-full text-meta text-muted whitespace-nowrap shrink-0"
          >
            <span
              className={`trop-dot ${wsConnected ? 'bg-confirm-dot' : 'bg-check-dot'}`}
              aria-hidden="true"
            />
            <span className="hidden xl:inline">{wsConnected ? t('Połączono') : t('Łączenie…')}</span>
          </span>
        ) : null}

        {/* Compact clickable Work Mode pill */}
        <div ref={modeMenuRef} className="relative min-w-[56px] shrink sm:shrink-0">
          <button
            type="button"
            data-testid="work-mode-pill"
            disabled={isRedlinePreview}
            aria-haspopup="menu"
            aria-expanded={modeMenuOpen}
            aria-label={
              mode === 'draft'
                ? t('Tryb pracy: Własny projekt')
                : t('Tryb pracy: Recenzja umowy')
            }
            title={
              isRedlinePreview
                ? t('Niedostępne w podglądzie porównania — wróć do dokumentu roboczego')
                : mode === 'draft'
                  ? t('Tryb: Własny projekt (edycja bezpośrednia)')
                  : t('Tryb: Recenzja umowy (Track Changes)')
            }
            onClick={() => {
              setMoreMenuOpen(false);
              setModeMenuOpen((open) => !open);
            }}
            className={`inline-flex items-center gap-1 h-7 max-w-full px-2 rounded-full text-meta font-medium transition-colors whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed ${
              !isRedlinePreview && mode === 'draft'
                ? 'bg-check-soft text-check border border-check-strong hover:bg-check-strong/80'
                : 'bg-selected/75 text-muted hover:text-heading hover:bg-selected border border-transparent'
            }`}
          >
            <span className="truncate">{mode === 'draft' ? t('Własny projekt') : t('Recenzja')}</span>
            <ChevronDown className="w-3 h-3 opacity-75 shrink-0" aria-hidden="true" />
          </button>

          {modeMenuOpen && !isRedlinePreview && (
            <div
              role="menu"
              aria-label={t('Tryb pracy dokumentu')}
              className="absolute left-0 mt-1.5 w-64 bg-card border border-edge rounded-[12px] shadow-dialog p-1 z-40"
            >
              <button
                type="button"
                role="menuitemradio"
                aria-checked={mode === 'review'}
                onClick={() => {
                  setModeMenuOpen(false);
                  onChangeMode('review');
                }}
                className={`w-full text-left px-2.5 py-2 rounded-ui flex items-start justify-between gap-2 transition-colors ${
                  mode === 'review' ? 'bg-selected text-heading' : 'text-ink hover:bg-surface'
                }`}
              >
                <div className="min-w-0">
                  <div className="text-label font-medium">{t('Recenzja umowy')}</div>
                  <div className="text-[11px] text-muted">{t('Edycje zapisują się jako Track Changes')}</div>
                </div>
                {mode === 'review' && <Check className="w-3.5 h-3.5 mt-0.5 shrink-0 text-heading" aria-hidden="true" />}
              </button>
              <button
                type="button"
                role="menuitemradio"
                aria-checked={mode === 'draft'}
                onClick={() => {
                  setModeMenuOpen(false);
                  onChangeMode('draft');
                }}
                className={`w-full text-left px-2.5 py-2 rounded-ui flex items-start justify-between gap-2 transition-colors ${
                  mode === 'draft' ? 'bg-selected text-heading' : 'text-ink hover:bg-surface'
                }`}
              >
                <div className="min-w-0">
                  <div className="text-label font-medium">{t('Własny projekt')}</div>
                  <div className="text-[11px] text-muted">{t('Edycja bezpośrednia z paskiem formatowania')}</div>
                </div>
                {mode === 'draft' && <Check className="w-3.5 h-3.5 mt-0.5 shrink-0 text-heading" aria-hidden="true" />}
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Right zone: Quiet ghost toggles + Single Primary CTA + Overflow Menu + Panel toggle */}
      <div className="flex items-center gap-1 shrink-0">
        {onToggleOutline && (
          <button
            type="button"
            data-testid="toggle-outline-btn"
            disabled={isRedlinePreview}
            aria-pressed={!isRedlinePreview && outlineOpen}
            aria-label={t('Konspekt')}
            title={
              isRedlinePreview
                ? t('Niedostępne w podglądzie porównania')
                : t('Pokaż lub ukryj konspekt (⌘\\)')
            }
            onClick={onToggleOutline}
            className="hidden min-[800px]:inline-flex items-center justify-center w-8 h-8 action-ghost transition-colors shrink-0 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <ListTree className="w-4 h-4" aria-hidden="true" />
          </button>
        )}

        {onToggleFormatting && (
          <button
            type="button"
            data-testid="toggle-formatting-btn"
            disabled={isRedlinePreview}
            aria-pressed={!isRedlinePreview && formattingOpen}
            title={
              isRedlinePreview
                ? t('Niedostępne w podglądzie porównania')
                : t('Narzędzia formatowania (⌘⌥R)')
            }
            onClick={onToggleFormatting}
            className="hidden min-[800px]:inline-flex items-center gap-1.5 h-8 px-2 text-label font-medium action-ghost transition-colors whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <span className="font-serif text-[13px] font-semibold leading-none" aria-hidden="true">{t('Aa')}</span>
            <span className="hidden lg:inline">{t('Formatuj')}</span>
          </button>
        )}

        {onOpenCompareModal && (
          <button
            type="button"
            onClick={onOpenCompareModal}
            aria-label={isComparing ? t('Porównywanie…') : t('Porównaj wersje')}
            title={t('Porównaj dwie wersje dokumentu')}
            className="hidden min-[800px]:inline-flex items-center gap-1.5 h-8 px-2 text-label font-medium action-ghost transition-colors whitespace-nowrap shrink-0"
          >
            <GitCompareArrows className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
            <span className="hidden lg:inline">{isComparing ? t('Porównywanie…') : t('Porównaj')}</span>
          </button>
        )}

        <button
          type="button"
          onClick={onOpenExportModal}
          disabled={isRedlinePreview}
          aria-label={t('Eksportuj dla klienta')}
          title={
            isRedlinePreview
              ? t('Niedostępne w podglądzie porównania — wróć do dokumentu roboczego')
              : t('Eksportuj dokument dla klienta (.klient.docx / .final.docx / PDF)')
          }
          className="inline-flex items-center gap-1.5 h-8 px-2.5 lg:px-3 text-label font-medium action-primary transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed"
        >
          <Download className="w-3.5 h-3.5 shrink-0 hidden md:inline" aria-hidden="true" />
          <span>{t('Eksportuj')}</span>
        </button>

        {/* Overflow menu (⋯) */}
        <div ref={moreMenuRef} className="relative shrink-0">
          <button
            type="button"
            data-testid="topbar-more-btn"
            aria-label={t('Więcej akcji')}
            aria-haspopup="menu"
            aria-expanded={moreMenuOpen}
            title={t('Więcej akcji')}
            onClick={() => {
              setModeMenuOpen(false);
              setMoreMenuOpen((open) => !open);
            }}
            className={`inline-flex items-center justify-center w-8 h-8 action-ghost transition-colors shrink-0 ${
              moreMenuOpen ? 'bg-selected text-heading' : ''
            }`}
          >
            <MoreHorizontal className="w-4 h-4" aria-hidden="true" />
          </button>

          {moreMenuOpen && (
            <div
              role="menu"
              aria-label={t('Więcej akcji dokumentu')}
              className="absolute right-0 mt-1.5 w-64 bg-card border border-edge rounded-[12px] shadow-dialog p-1 z-40"
            >
              {/* Narrow window: these buttons do not fit in the bar and move here. */}
              <div className="min-[800px]:hidden">
                {onToggleOutline && (
                  <button
                    type="button"
                    role="menuitemcheckbox"
                    data-testid="menu-toggle-outline"
                    aria-checked={!isRedlinePreview && outlineOpen}
                    disabled={isRedlinePreview}
                    onClick={() => {
                      setMoreMenuOpen(false);
                      onToggleOutline();
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center gap-2 transition-colors disabled:opacity-45 disabled:cursor-not-allowed"
                  >
                    <ListTree className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                    <span className="truncate flex-1">{t('Konspekt')}</span>
                    {!isRedlinePreview && outlineOpen && <Check className="w-3.5 h-3.5 shrink-0 text-heading" aria-hidden="true" />}
                  </button>
                )}
                {onToggleFormatting && (
                  <button
                    type="button"
                    role="menuitemcheckbox"
                    data-testid="menu-toggle-formatting"
                    aria-checked={!isRedlinePreview && formattingOpen}
                    disabled={isRedlinePreview}
                    onClick={() => {
                      setMoreMenuOpen(false);
                      onToggleFormatting();
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center gap-2 transition-colors disabled:opacity-45 disabled:cursor-not-allowed"
                  >
                    <span className="w-3.5 text-center font-serif text-[12px] font-semibold leading-none text-muted shrink-0" aria-hidden="true">{t('Aa')}</span>
                    <span className="truncate flex-1">{t('Formatuj')}</span>
                    {!isRedlinePreview && formattingOpen && <Check className="w-3.5 h-3.5 shrink-0 text-heading" aria-hidden="true" />}
                  </button>
                )}
                {onOpenCompareModal && (
                  <button
                    type="button"
                    role="menuitem"
                    data-testid="menu-compare"
                    onClick={() => {
                      setMoreMenuOpen(false);
                      onOpenCompareModal();
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center gap-2 transition-colors disabled:opacity-45 disabled:cursor-not-allowed"
                  >
                    <GitCompareArrows className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                    <span className="truncate">{isComparing ? t('Porównywanie…') : t('Porównaj wersje')}</span>
                  </button>
                )}
                <button
                  type="button"
                  role="menuitem"
                  data-testid="menu-toggle-theme"
                  onClick={() => {
                    setMoreMenuOpen(false);
                    handleThemeToggle();
                  }}
                  className="sm:hidden w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center gap-2 transition-colors"
                >
                  <SunMoon className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                  <span className="truncate">{themeLabel}</span>
                </button>
                <div className="my-1 border-t border-rule" role="separator" />
              </div>
              <button
                type="button"
                role="menuitem"
                data-testid="menu-save-working-copy"
                disabled={isSaving || isRedlinePreview}
                onClick={() => {
                  setMoreMenuOpen(false);
                  onSaveWorkingCopy();
                }}
                className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <span className="inline-flex items-center gap-2 min-w-0">
                  <Save className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                  <span className="truncate">{isSaving ? t('Zapisywanie…') : t('Zapisz kopię')}</span>
                </span>
                <kbd className="font-mono text-[11px] text-muted bg-surface px-1.5 py-0.5 rounded-ui shrink-0">
                  ⌘S
                </kbd>
              </button>

              <button
                type="button"
                role="menuitem"
                data-testid="menu-mcp-connect"
                onClick={() => {
                  setMoreMenuOpen(false);
                  onOpenMcpModal();
                }}
                className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors"
              >
                <span className="inline-flex items-center gap-2 min-w-0">
                  <Plug className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                  <span className="truncate">{t('Połączenie z asystentem')}</span>
                </span>
                <span
                  className={`trop-dot ${wsConnected ? 'bg-confirm-dot' : 'bg-check-dot'}`}
                  title={wsConnected ? t('Połączenie lokalne aktywne') : t('Łączenie…')}
                  aria-hidden="true"
                />
              </button>

              <button
                type="button"
                role="menuitem"
                disabled={isRedlinePreview}
                onClick={() => {
                  setMoreMenuOpen(false);
                  onChangeMode(mode === 'review' ? 'draft' : 'review');
                }}
                className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <span className="truncate">
                  {mode === 'review' ? t('Tryb pracy: Własny projekt') : t('Tryb pracy: Recenzja umowy')}
                </span>
              </button>

              <div className="my-1 border-t border-rule" role="separator" />

              {onOpenCommandPalette && (
                <button
                  type="button"
                  role="menuitem"
                  data-testid="menu-command-palette"
                  onClick={() => {
                    setMoreMenuOpen(false);
                    onOpenCommandPalette();
                  }}
                  className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors"
                >
                  <span className="inline-flex items-center gap-2 min-w-0">
                    <Command className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                    <span className="truncate">{t('Polecenia')}</span>
                  </span>
                  <kbd className="font-mono text-[11px] text-muted bg-surface px-1.5 py-0.5 rounded-ui shrink-0">
                    ⌘K
                  </kbd>
                </button>
              )}

              {onOpenShortcutsHelp && (
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setMoreMenuOpen(false);
                    onOpenShortcutsHelp();
                  }}
                  className="w-full text-left px-2.5 py-1.5 rounded-ui text-label text-ink hover:bg-surface flex items-center justify-between gap-2 transition-colors"
                >
                  <span className="inline-flex items-center gap-2 min-w-0">
                    <Keyboard className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                    <span className="truncate">{t('Skróty klawiaturowe')}</span>
                  </span>
                  <kbd className="font-mono text-[11px] text-muted bg-surface px-1.5 py-0.5 rounded-ui shrink-0">
                    ?
                  </kbd>
                </button>
              )}

              <div className="my-1 border-t border-rule" role="separator" />
              <div className="px-1.5 py-1">
                <LanguageSwitch inMenu />
              </div>
            </div>
          )}
        </div>

        <button
          type="button"
          data-testid="theme-toggle-btn"
          onClick={handleThemeToggle}
          aria-label={themeLabel}
          title={themeLabel}
          className="hidden sm:inline-flex items-center justify-center w-8 h-8 action-ghost transition-colors shrink-0"
        >
          <svg
            viewBox="0 0 24 24"
            className="w-4 h-4 fill-none stroke-current"
            strokeWidth={1.7}
            strokeLinecap="round"
            strokeLinejoin="round"
            aria-hidden="true"
          >
            <g className="theme-moon">
              <path d="M20.5 13A8.5 8.5 0 0 1 11 3.5 8.5 8.5 0 1 0 20.5 13Z" />
            </g>
            <g className="theme-sun">
              <circle cx="12" cy="12" r="4" />
              <path d="M12 2v2m0 16v2M2 12h2m16 0h2M4.9 4.9l1.4 1.4m11.4 11.4 1.4 1.4m0-14.2-1.4 1.4M6.3 17.7l-1.4 1.4" />
            </g>
          </svg>
        </button>

        <button
          type="button"
          onClick={onToggleSidebar}
          aria-label={sidebarOpen ? t('Zwiń panel boczny') : t('Rozwiń panel boczny')}
          title={
            sidebarOpen
              ? t('Zwiń panel boczny')
              : openChangeCount > 0
                ? t`Rozwiń panel boczny (otwarte zmiany: ${openChangeCount})`
                : t('Rozwiń panel boczny')
          }
          className={`inline-flex items-center justify-center h-8 action-ghost transition-colors shrink-0 ${
            !sidebarOpen && openChangeCount > 0 ? 'gap-1 px-2' : 'w-8'
          }`}
        >
          {sidebarOpen ? (
            <PanelRightClose className="w-4 h-4" aria-hidden="true" />
          ) : (
            <>
              <PanelRightOpen className="w-4 h-4" aria-hidden="true" />
              {openChangeCount > 0 && (
                <span className="font-mono text-meta tabular-nums leading-none">{openChangeCount}</span>
              )}
            </>
          )}
        </button>
      </div>
    </header>
  );
}

export const TopBar = memo(TopBarImpl);
