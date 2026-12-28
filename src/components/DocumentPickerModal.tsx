import { useEffect, useRef, useState } from 'react';
import { Eye, FilePlus2, FileText, GitCompareArrows, RotateCcw, Search, Upload, X } from 'lucide-react';
import { useModalFocus } from './useModalFocus';
import type { RedlineFileSummary, WorkspaceFileSummary } from '../core/types';
import { t, tm } from '../i18n';

interface DocumentPickerModalProps {
  files: WorkspaceFileSummary[];
  redlineFiles?: RedlineFileSummary[];
  currentFileName: string;
  activeRedlineFileName?: string | null;
  workspaceDir: string;
  onClose: () => void;
  onOpenFile: (relativePath: string) => Promise<void>;
  onOpenRedlinePreview?: (relativePath: string) => Promise<void>;
  onUploadFile: (file: File) => Promise<void>;
  onNewDocument?: () => void;
  onResetCurrent: () => Promise<void>;
}

/** Letter case and Polish letters do not matter: "zolta umowa" finds "Żółta_umowa.docx". */
const searchable = (value: string) =>
  value.toLocaleLowerCase('pl').replace(/ł/g, 'l').normalize('NFD').replace(/[\u0300-\u036f]/g, '');

export function filterFilesByName<T extends { fileName: string }>(files: readonly T[], query: string): T[] {
  const words = searchable(query).split(/\s+/).filter(Boolean);
  return files.filter((file) => words.every((word) => searchable(file.fileName).includes(word)));
}

export function DocumentPickerModal({
  files,
  redlineFiles = [],
  currentFileName,
  activeRedlineFileName = null,
  workspaceDir,
  onClose,
  onOpenFile,
  onOpenRedlinePreview,
  onUploadFile,
  onNewDocument,
  onResetCurrent,
}: DocumentPickerModalProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const dialogRef = useRef<HTMLDivElement>(null);
  const searchRef = useRef<HTMLInputElement>(null);
  useModalFocus(dialogRef, searchRef);
  const [query, setQuery] = useState('');
  /** Row chosen with the arrow keys; null: none yet (Enter then opens the first match, but only of a typed name). */
  const [picked, setPicked] = useState<number | null>(null);
  const shownFiles = filterFilesByName(files, query);
  const shownRedlines = onOpenRedlinePreview ? filterFilesByName(redlineFiles, query) : [];
  const rowCount = shownFiles.length + shownRedlines.length;
  const marked = picked ?? (query.trim() && rowCount > 0 ? 0 : null);

  useEffect(() => {
    dialogRef.current?.querySelector('[data-marked="true"]')?.scrollIntoView({ block: 'nearest' });
  }, [marked]);

  const openFile = async (relativePath: string) => {
    setError(null);
    setBusy(true);
    try {
      await onOpenFile(relativePath);
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Błąd otwierania pliku.'));
    } finally {
      setBusy(false);
    }
  };

  const openRedline = async (relativePath: string) => {
    setError(null);
    setBusy(true);
    try {
      await onOpenRedlinePreview?.(relativePath);
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Błąd otwierania podglądu porównania.'));
    } finally {
      setBusy(false);
    }
  };

  const openRow = (index: number) => {
    if (busy) return;
    const file = shownFiles[index];
    const redline = shownRedlines[index - shownFiles.length];
    if (file) void openFile(file.relativePath);
    else if (redline) void openRedline(redline.relativePath);
  };

  const handleUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setError(null);
    setBusy(true);
    try {
      await onUploadFile(file);
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Nie udało się wgrać pliku .docx.'));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-labelledby="doc-picker-title"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
    >
      <div className="w-full max-w-lg bg-card border border-rule rounded-[12px] shadow-dialog overflow-hidden">
        <div className="px-6 py-4 border-b border-rule flex items-center justify-between gap-4">
          <div>
            <h2 id="doc-picker-title" className="text-dialog-title font-medium text-heading">{t('Dokumenty w katalogu roboczym')}</h2>
            <p className="text-label text-muted font-mono truncate max-w-sm mt-0.5">
              {workspaceDir}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label={t('Zamknij wybór dokumentu')}
            className="p-2 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="p-6 space-y-4 max-h-[75vh] overflow-y-auto">
          <div className="relative">
            <Search
              className="w-3.5 h-3.5 text-muted pointer-events-none absolute left-3 top-1/2 -translate-y-1/2"
              aria-hidden="true"
            />
            <input
              ref={searchRef}
              type="text"
              value={query}
              onChange={(e) => {
                setQuery(e.target.value);
                setPicked(null);
              }}
              onKeyDown={(e) => {
                if (e.nativeEvent.isComposing) return;
                if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && rowCount > 0) {
                  e.preventDefault();
                  const step = e.key === 'ArrowDown' ? 1 : -1;
                  setPicked(marked === null ? (step === 1 ? 0 : rowCount - 1) : (marked + step + rowCount) % rowCount);
                } else if (e.key === 'Enter') {
                  e.preventDefault();
                  if (marked !== null) openRow(marked);
                }
              }}
              placeholder={t('Wpisz część nazwy i naciśnij Enter…')}
              aria-label={t('Szukaj dokumentu po nazwie')}
              data-testid="doc-picker-search"
              className="field w-full pl-9 pr-3 py-2 text-ui"
            />
          </div>

          {rowCount === 0 && query.trim() && (
            <p role="status" className="px-1 text-label text-muted">
              {t`Brak dokumentu pasującego do „${query.trim()}”.`}
            </p>
          )}

          <div hidden={shownFiles.length === 0} className="divide-y divide-rule border border-rule rounded-ui overflow-hidden" data-testid="doc-picker-original-list">
            {shownFiles.map((f, index) => {
              const isActive = !activeRedlineFileName && f.fileName === currentFileName;
              return (
                <button
                  key={f.fileName}
                  type="button"
                  disabled={busy}
                  data-marked={marked === index}
                  onClick={() => void openFile(f.relativePath)}
                  className={`w-full px-4 py-3 text-left flex items-center justify-between gap-3 transition-colors focus-visible:-outline-offset-2 data-[marked=true]:shadow-[inset_3px_0_0_var(--focus)] data-[marked=true]:bg-selected ${
                    isActive ? 'bg-selected enabled:hover:bg-selected-hover' : 'bg-paper enabled:hover:bg-surface'
                  }`}
                >
                  <div className="flex items-center gap-2.5 min-w-0">
                    <FileText className="w-4 h-4 text-muted shrink-0" aria-hidden="true" />
                    <div className="min-w-0">
                      <div className="text-ui font-medium text-ink truncate">
                        {f.fileName}
                      </div>
                      <div className="text-meta text-muted tabular-nums">
                        {(f.sizeBytes / 1024).toFixed(1)}{' '}{t('KB')}{f.hasWorkingCopy ? t(' · zapisana kopia robocza (.asystent.docx)') : t(' · oryginał')}
                      </div>
                    </div>
                  </div>
                  {isActive && (
                    <span className="text-label font-medium text-ink shrink-0">{t('Aktywny')}</span>
                  )}
                </button>
              );
            })}
          </div>

          {shownRedlines.length > 0 && (
            <div className="space-y-2" data-testid="doc-picker-redline-section">
              <div className="flex items-center gap-1.5 text-label font-medium text-heading">
                <Eye className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                <span>{t('Porównania (.redline.docx) — podgląd tylko do odczytu')}</span>
              </div>
              <div className="divide-y divide-rule border border-rule rounded-ui overflow-hidden">
                {shownRedlines.map((f, index) => {
                  const isActivePreview = activeRedlineFileName === f.fileName;
                  return (
                    <button
                      key={f.fileName}
                      type="button"
                      disabled={busy}
                      data-testid="doc-picker-redline-item"
                      data-redline-file={f.fileName}
                      data-marked={marked === shownFiles.length + index}
                      onClick={() => void openRedline(f.relativePath)}
                      className={`w-full px-4 py-2.5 text-left flex items-center justify-between gap-3 transition-colors focus-visible:-outline-offset-2 data-[marked=true]:shadow-[inset_3px_0_0_var(--focus)] data-[marked=true]:bg-selected ${
                        isActivePreview ? 'bg-selected enabled:hover:bg-selected-hover' : 'bg-paper enabled:hover:bg-surface'
                      }`}
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <GitCompareArrows className="w-4 h-4 text-muted shrink-0" aria-hidden="true" />
                        <div className="min-w-0">
                          <div className="text-ui font-medium text-ink truncate">
                            {f.fileName}
                          </div>
                          <div className="text-meta text-muted tabular-nums">
                            {(f.sizeBytes / 1024).toFixed(1)}{' '}{t('KB · tylko do odczytu')}</div>
                        </div>
                      </div>
                      <span className="text-label font-medium text-muted shrink-0">
                        {isActivePreview ? t('Aktywny podgląd') : t('Podgląd')}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {error && (
            <p className="text-label text-danger bg-danger-soft border border-danger-strong rounded-ui px-3 py-2">
              {tm(error)}
            </p>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-rule">
            <div className="flex flex-wrap items-center gap-2">
              {onNewDocument && (
                <button
                  type="button"
                  disabled={busy}
                  data-testid="doc-picker-new-doc"
                  onClick={onNewDocument}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium action-primary transition-colors"
                >
                  <FilePlus2 className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>{t('Nowy dokument')}</span>
                </button>
              )}
              <input
                ref={fileInputRef}
                type="file"
                accept=".docx"
                onChange={handleUpload}
                className="hidden"
              />
              <button
                type="button"
                disabled={busy}
                onClick={() => fileInputRef.current?.click()}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium transition-colors ${
                  onNewDocument ? 'action-secondary' : 'action-primary'
                }`}
              >
                <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                <span>{t('Wgraj własny plik .docx')}</span>
              </button>
            </div>

            <button
              type="button"
              disabled={busy}
              onClick={async () => {
                if (!window.confirm(t('Przywrócić dokument do stanu z pliku oryginalnego? Wszystkie niezapisane poprawki, propozycje Asystenta i decyzje w tej sesji zostaną odrzucone.'))) {
                  return;
                }
                setBusy(true);
                try {
                  await onResetCurrent();
                  onClose();
                } finally {
                  setBusy(false);
                }
              }}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium action-secondary transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{t('Przywróć oryginał')}</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
