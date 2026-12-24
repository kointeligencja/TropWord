import { useEffect, useRef, useState } from 'react';
import { FilePlus2, X } from 'lucide-react';
import { useModalFocus } from './useModalFocus';
import {
  DOCUMENT_FONT_PRESETS,
  DOCUMENT_TEMPLATES,
  type DocumentFontPreset,
  type DocumentTemplateId,
} from '../core/document-templates';
import { t, tm } from '../i18n';

export interface NewDocumentModalProps {
  existingFileNames?: readonly string[];
  onClose: () => void;
  onCreate: (input: {
    fileName: string;
    template: DocumentTemplateId;
    fontPreset: DocumentFontPreset;
  }) => Promise<void>;
}

/**
 * QA R2 P2-12: validates a new document filename before creation so path separators or OS-forbidden characters
 * (e.g. `a/b\c?.docx`) are rejected explicitly instead of being silently rewritten to `c_.docx`.
 */
export function validateNewDocumentFileName(raw: string): string | null {
  const trimmed = raw.trim();
  if (!trimmed) return t('Podaj nazwę nowego pliku .docx.');
  if (/[\\/]/.test(trimmed)) {
    return t('Nazwa nowego dokumentu nie może zawierać ścieżek ani znaków „/” lub „\\”. Wpisz samą nazwę pliku.');
  }
  if (/[\u202A-\u202E\u2066-\u2069]/.test(trimmed)) {
    return t('Nazwa nowego dokumentu zawiera ukryty znak sterujący kierunkiem tekstu (bidi). Usuń go z nazwy pliku.');
  }
  // eslint-disable-next-line no-control-regex
  if (/[<>:"|?*\x00-\x1f]/.test(trimmed)) {
    return t('Nazwa nowego dokumentu zawiera niedozwolone znaki (< > : " | ? *). Użyj liter, cyfr, spacji, myślnika lub podkreślenia.');
  }
  const stem = trimmed.replace(/\.docx$/i, '').replace(/[. ]+$/g, '');
  if (!stem || /^\.+$/.test(stem)) {
    return t('Podaj właściwą nazwę pliku przed rozszerzeniem .docx.');
  }
  return null;
}

function suggestUniqueFileName(base: string, existing: readonly string[]): string {
  const taken = new Set(existing.map((n) => n.toLowerCase()));
  if (!taken.has(base.toLowerCase())) return base;
  const stem = base.replace(/\.docx$/i, '');
  for (let i = 2; i < 100; i += 1) {
    const candidate = `${stem}_${i}.docx`;
    if (!taken.has(candidate.toLowerCase())) return candidate;
  }
  return base;
}

export function NewDocumentModal({
  existingFileNames = [],
  onClose,
  onCreate,
}: NewDocumentModalProps) {
  const dialogRef = useRef<HTMLDivElement>(null);
  const nameRef = useRef<HTMLInputElement>(null);
  useModalFocus(dialogRef, nameRef);
  // The suggested name is selected without ".docx": typing replaces it, Enter creates the document.
  useEffect(() => {
    const input = nameRef.current;
    input?.setSelectionRange(0, input.value.replace(/\.docx$/i, '').length);
  }, []);
  const [template, setTemplate] = useState<DocumentTemplateId>('contract_light');
  const [fontPreset, setFontPreset] = useState<DocumentFontPreset>('calibri');
  const [fileName, setFileName] = useState<string>(() =>
    suggestUniqueFileName(DOCUMENT_TEMPLATES[0].defaultFileName, existingFileNames),
  );
  const [fileNameTouched, setFileNameTouched] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSelectTemplate = (id: DocumentTemplateId) => {
    setTemplate(id);
    if (!fileNameTouched) {
      const meta = DOCUMENT_TEMPLATES.find((t) => t.id === id) ?? DOCUMENT_TEMPLATES[0];
      setFileName(suggestUniqueFileName(meta.defaultFileName, existingFileNames));
    }
  };

  const nameValidationError = fileNameTouched ? validateNewDocumentFileName(fileName) : null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const validationError = validateNewDocumentFileName(fileName);
    if (validationError) {
      setFileNameTouched(true);
      setError(validationError);
      return;
    }
    const trimmed = fileName.trim();
    setError(null);
    setBusy(true);
    try {
      await onCreate({ fileName: trimmed, template, fontPreset });
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : t('Nie udało się utworzyć nowego dokumentu.'));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-labelledby="new-doc-title"
      data-testid="new-document-modal"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
    >
      <div className="w-full max-w-xl bg-card border border-rule rounded-[12px] shadow-dialog overflow-hidden">
        <div className="px-6 py-4 border-b border-rule flex items-center justify-between gap-4">
          <div>
            <h2 id="new-doc-title" className="text-dialog-title font-medium text-heading">{t('Nowy dokument (Legal Design v0)')}</h2>
            <p className="text-label text-muted mt-0.5">{t('Tworzy czysty plik .docx i otwiera go w trybie Własny projekt (0 ostrzeżeń PDF).')}</p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label={t('Zamknij tworzenie dokumentu')}
            className="p-2 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-4 max-h-[82vh] overflow-y-auto">
          <div className="space-y-1.5">
            <label htmlFor="new-doc-filename" className="block text-label font-medium text-heading">{t('Nazwa pliku (.docx)')}</label>
            <input
              ref={nameRef}
              id="new-doc-filename"
              data-testid="new-doc-filename-input"
              type="text"
              value={fileName}
              disabled={busy}
              onChange={(e) => {
                setFileNameTouched(true);
                setError(null);
                setFileName(e.target.value);
              }}
              placeholder={t('Nowa_umowa_B2B.docx')}
              className="w-full px-3 py-2 text-ui bg-paper text-ink border border-rule rounded-ui focus:outline-none focus:ring-1 focus:ring-ink"
            />
          </div>

          <div className="space-y-2">
            <div className="text-label font-medium text-heading">{t('Szablon startowy')}</div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2" role="radiogroup" aria-label={t('Szablon dokumentu')}>
              {DOCUMENT_TEMPLATES.map((tpl) => {
                const selected = template === tpl.id;
                return (
                  <button
                    key={tpl.id}
                    type="button"
                    role="radio"
                    aria-checked={selected}
                    data-testid={`new-doc-template-${tpl.id}`}
                    disabled={busy}
                    onClick={() => handleSelectTemplate(tpl.id)}
                    className={`p-3 text-left rounded-ui border transition-colors ${
                      selected
                        ? 'bg-selected border-ink/50'
                        : 'bg-paper border-rule hover:bg-surface'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-ui font-medium text-heading leading-snug">{tm(tpl.label)}</span>
                    </div>
                    <p className="text-meta text-muted mt-1 leading-snug">{tm(tpl.description)}</p>
                  </button>
                );
              })}
            </div>
          </div>

          <div className="space-y-2">
            <div className="text-label font-medium text-heading">{t('Czcionka dokumentu (zgodna 1:1 z Word i PDF)')}</div>
            <div className="grid grid-cols-3 gap-2" role="radiogroup" aria-label={t('Profil czcionki')}>
              {DOCUMENT_FONT_PRESETS.map((fp) => {
                const selected = fontPreset === fp.id;
                return (
                  <button
                    key={fp.id}
                    type="button"
                    role="radio"
                    aria-checked={selected}
                    data-testid={`new-doc-font-${fp.id}`}
                    disabled={busy}
                    onClick={() => setFontPreset(fp.id)}
                    className={`px-3 py-2 text-left rounded-ui border transition-colors ${
                      selected
                        ? 'bg-selected border-ink/50'
                        : 'bg-paper border-rule hover:bg-surface'
                    }`}
                  >
                    <div className="text-label font-medium text-heading">{fp.label}</div>
                    <div className="text-meta text-muted truncate">{tm(fp.hint)}</div>
                  </button>
                );
              })}
            </div>
          </div>

          {(error || nameValidationError) && (
            <p role="alert" className="text-label text-danger bg-danger-soft border border-danger-strong rounded-ui px-3 py-2">
              {tm(error ?? nameValidationError)}
            </p>
          )}

          <div className="flex items-center justify-end gap-2 pt-2 border-t border-rule">
            <button
              type="button"
              disabled={busy}
              onClick={onClose}
              className="px-3.5 py-1.5 text-label font-medium action-secondary transition-colors"
            >{t('Anuluj')}</button>
            <button
              type="submit"
              disabled={busy || Boolean(nameValidationError)}
              data-testid="new-doc-submit"
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-label font-medium action-primary transition-colors"
            >
              <FilePlus2 className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{busy ? t('Tworzenie…') : t('Utwórz i otwórz')}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
