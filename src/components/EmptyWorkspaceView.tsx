import { useRef, useState } from 'react';
import { LanguageSwitch } from './LanguageSwitch';
import { AlertCircle, FilePlus2, FileText, FolderOpen, RefreshCw, Upload } from 'lucide-react';
import { t, tm } from '../i18n';

export interface EmptyWorkspaceFileItem {
  fileName: string;
  relativePath: string;
  sizeBytes: number;
}

export interface EmptyWorkspaceViewProps {
  workspaceDir: string;
  files: readonly EmptyWorkspaceFileItem[];
  initialError?: string | null;
  onNewDocument: () => void;
  onUploadFile: (file: File) => Promise<void>;
  onOpenFile: (relativePath: string) => Promise<void>;
  onRefresh: () => Promise<void>;
}

export function EmptyWorkspaceView({
  workspaceDir,
  files,
  initialError = null,
  onNewDocument,
  onUploadFile,
  onOpenFile,
  onRefresh,
}: EmptyWorkspaceViewProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState<'upload' | 'open' | 'refresh' | null>(null);
  const [error, setError] = useState<string | null>(initialError);
  const [dragging, setDragging] = useState(false);

  const handleUpload = async (file: File | undefined) => {
    if (!file || busy) return;
    setError(null);
    setBusy('upload');
    try {
      await onUploadFile(file);
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Nie udało się wgrać pliku .docx.'));
    } finally {
      setBusy(null);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleOpen = async (relativePath: string) => {
    if (busy) return;
    setError(null);
    setBusy('open');
    try {
      await onOpenFile(relativePath);
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Nie udało się otworzyć dokumentu.'));
    } finally {
      setBusy(null);
    }
  };

  const handleRefresh = async () => {
    if (busy) return;
    setError(null);
    setBusy('refresh');
    try {
      await onRefresh();
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Nie udało się odświeżyć katalogu roboczego.'));
    } finally {
      setBusy(null);
    }
  };

  const hasFiles = files.length > 0;

  return (
    <div
      className="h-screen flex items-center justify-center bg-chrome p-6 overflow-y-auto"
      data-testid="empty-workspace-screen"
    >
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragging(false);
          const dropped = e.dataTransfer.files?.[0];
          void handleUpload(dropped);
        }}
        className={`max-w-lg w-full bg-card border rounded-[12px] shadow-dialog p-6 space-y-5 transition-colors ${
          dragging ? 'border-ink bg-selected/40' : 'border-rule'
        }`}
      >
        <div className="flex justify-end"><LanguageSwitch /></div>
        <div className="flex items-start gap-3">
          <div className="w-10 h-10 rounded-[10px] bg-surface border border-rule flex items-center justify-center shrink-0 text-heading">
            <FolderOpen className="w-5 h-5" />
          </div>
          <div className="min-w-0 space-y-1">
            <h1 className="text-dialog-title font-medium text-heading">
              {hasFiles ? t('Wybierz lub utwórz dokument') : t('Katalog roboczy jest pusty')}
            </h1>
            <p className="text-ui text-muted leading-relaxed">
              {hasFiles
                ? t('Nie otwarto automatycznie żadnego pliku. Wybierz dokument z listy, utwórz nowy z szablonu albo wgraj plik .docx.')
                : t('Utwórz nowy dokument z szablonu Legal Design albo wgraj (lub przeciągnij tutaj) plik .docx. Oryginały klientów nigdy nie są nadpisywane.')}
            </p>
          </div>
        </div>

        <p data-testid="empty-next-step" className="text-ui text-heading leading-relaxed">
          {hasFiles
            ? t`Następny krok: napisz do asystenta AI „Otwórz ${files[0]!.fileName}” albo wybierz plik z listy poniżej.`
            : t('Następny krok: skopiuj umowę (.docx) do folderu poniżej albo przeciągnij ją tutaj, a potem napisz do asystenta AI, żeby ją otworzył.')}
        </p>

        {workspaceDir && (
          <div className="px-3 py-2 rounded-ui bg-surface border border-rule text-meta text-muted font-mono truncate" title={workspaceDir}>
            {workspaceDir}
          </div>
        )}

        {error && (
          <div
            role="alert"
            data-testid="empty-workspace-error"
            className="flex items-start gap-2 px-3 py-2.5 rounded-ui border border-reject-border bg-reject-bg text-ui text-reject-ink"
          >
            <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
            <span>{tm(error)}</span>
          </div>
        )}

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            data-testid="empty-new-doc-btn"
            disabled={busy !== null}
            onClick={onNewDocument}
            className="inline-flex items-center gap-2 px-4 py-2 text-ui font-medium action-primary disabled:opacity-50"
          >
            <FilePlus2 className="w-4 h-4" />{t('Nowy dokument')}</button>

          <button
            type="button"
            data-testid="empty-upload-doc-btn"
            disabled={busy !== null}
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-2 px-4 py-2 text-ui font-medium action-secondary disabled:opacity-50"
          >
            <Upload className="w-4 h-4" />
            {busy === 'upload' ? t('Wgrywanie…') : t('Wgraj plik .docx')}
          </button>

          <button
            type="button"
            data-testid="empty-refresh-btn"
            disabled={busy !== null}
            onClick={() => void handleRefresh()}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-ui text-muted hover:text-heading rounded-ui hover:bg-surface transition-colors disabled:opacity-50"
            title={t('Sprawdź ponownie pliki w katalogu roboczym')}
          >
            <RefreshCw className={`w-3.5 h-3.5 ${busy === 'refresh' ? 'animate-spin' : ''}`} />{t('Odśwież')}</button>

          <input
            ref={fileInputRef}
            type="file"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            data-testid="empty-upload-input"
            className="hidden"
            onChange={(e) => void handleUpload(e.target.files?.[0])}
          />
        </div>

        {hasFiles && (
          <div className="space-y-1.5 pt-2 border-t border-rule">
            <div className="text-label font-medium text-muted">{t('Pliki w katalogu roboczym')}</div>
            <div className="space-y-1 max-h-48 overflow-y-auto">
              {files.map((file) => (
                <button
                  key={file.relativePath}
                  type="button"
                  disabled={busy !== null}
                  onClick={() => void handleOpen(file.relativePath)}
                  className="w-full flex items-center justify-between gap-2 px-3 py-2 rounded-ui border border-rule bg-surface hover:bg-selected/50 text-left transition-colors disabled:opacity-50"
                >
                  <span className="inline-flex items-center gap-2 min-w-0 text-ui text-heading truncate">
                    <FileText className="w-4 h-4 shrink-0 text-muted" />
                    <span className="truncate">{file.fileName}</span>
                  </span>
                  <span className="text-meta text-muted shrink-0">
                    {Math.max(1, Math.round(file.sizeBytes / 1024))}{' '}{t('KB')}</span>
                </button>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
