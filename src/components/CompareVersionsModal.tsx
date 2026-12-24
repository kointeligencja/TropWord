import { useRef } from 'react';
import { useModalFocus } from './useModalFocus';
import { AlertTriangle, CheckCircle2, Download, Eye, GitCompareArrows, Loader2, X } from 'lucide-react';
import type {
  CompareWorkspaceResult,
  OpenChangesPolicy,
  WorkspaceFileSummary,
} from '../core/types';

export type OpenChangesChoice = Exclude<OpenChangesPolicy, 'refuse'>;

export interface DiskCompareContext {
  sessionLabel: string;
  diskLabel: string;
  expectedOutputName: string;
}

export interface CompareVersionsModalProps {
  files: WorkspaceFileSummary[];
  /** QA R4 F4: versions the lawyer sent (`.final.docx`, `.klient.docx`), offered only as Wersja A. */
  sentFiles?: WorkspaceFileSummary[];
  left: string;
  right: string;
  leftPolicy: OpenChangesChoice | null;
  rightPolicy: OpenChangesChoice | null;
  overwrite: boolean;
  isComparing: boolean;
  result: CompareWorkspaceResult | null;
  error: string | null;
  diskCompare?: DiskCompareContext | null;
  onChangeLeft: (value: string) => void;
  onChangeRight: (value: string) => void;
  onChangeLeftPolicy: (value: OpenChangesChoice) => void;
  onChangeRightPolicy: (value: OpenChangesChoice) => void;
  onChangeOverwrite: (value: boolean) => void;
  onSubmit: () => void;
  isOpeningRedline?: boolean;
  onOpenRedlinePreview?: (fileName: string) => void;
  onClose: () => void;
}

const OOXML_PART_LABELS: Array<[RegExp, string]> = [
  [/^word\/document\.xml$/i, 'treść główna'],
  [/^word\/header\d*\.xml$/i, 'nagłówki'],
  [/^word\/footer\d*\.xml$/i, 'stopki'],
  [/^word\/footnotes\.xml$/i, 'przypisy dolne'],
  [/^word\/endnotes\.xml$/i, 'przypisy końcowe'],
];

function humanizeOoxmlPart(part: string): string {
  for (const [pattern, label] of OOXML_PART_LABELS) {
    if (pattern.test(part)) return label;
  }
  return 'elementy dokumentu';
}

/**
 * Formats a comparison refusal into plain, actionable Polish for the lawyer without leaking raw OOXML
 * archive paths (`word/document.xml`, `word/header4.xml`, etc.).
 */
export function formatCompareRefusalReason(refusal: Extract<CompareWorkspaceResult, { ok: false }>): string {
  if (refusal.code === 'reversibility_mismatch') {
    const rawParts = refusal.reason.match(/\bword\/[a-z0-9_.-]+\.xml\b/gi) ?? [];
    const seen = new Set<string>();
    const humanParts: string[] = [];
    for (const part of rawParts) {
      const label = humanizeOoxmlPart(part);
      if (!seen.has(label)) {
        seen.add(label);
        humanParts.push(label);
      }
    }
    const where = humanParts.length > 0 ? ` (rozbieżność w częściach: ${humanParts.join(', ')})` : '';
    return (
      `Nie udało się zbudować w pełni odwracalnego porównania tych dwóch plików${where}. ` +
      'Zwykle dzieje się tak, gdy pliki zawierają otwarte zmiany śledzone albo pochodzą z dwóch różnych dokumentów. ' +
      'Wybierz „przyjmij je” lub „odrzuć je” dla otwartych zmian i porównaj ponownie, albo upewnij się, że porównujesz dwie wersje tej samej umowy.'
    );
  }
  return refusal.reason.replace(/\bword\/[a-z0-9_.-]+\.xml\b/gi, (part) => humanizeOoxmlPart(part));
}

const OPEN_CHANGE_CHOICES: Array<{ value: OpenChangesChoice; label: string }> = [
  { value: 'accept', label: 'przyjmij je' },
  { value: 'reject', label: 'odrzuć je' },
  { value: 'preserve', label: 'zachowaj je jako zmiany' },
];

export function CompareVersionsModal({
  files,
  sentFiles = [],
  left,
  right,
  leftPolicy,
  rightPolicy,
  overwrite,
  isComparing,
  result,
  error,
  diskCompare = null,
  onChangeLeft,
  onChangeRight,
  onChangeLeftPolicy,
  onChangeRightPolicy,
  onChangeOverwrite,
  onSubmit,
  isOpeningRedline = false,
  onOpenRedlinePreview,
  onClose,
}: CompareVersionsModalProps) {
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef);
  const rightFileName = diskCompare?.diskLabel ?? (files.find((f) => f.relativePath === right)?.fileName ?? right);
  const leftFileName = diskCompare?.sessionLabel ?? (files.find((f) => f.relativePath === left)?.fileName ?? left);
  const expectedOutputName =
    diskCompare?.expectedOutputName ??
    (rightFileName ? `${rightFileName.replace(/\.docx$/i, '')}.redline.docx` : '');

  const refusal = result && !result.ok ? result : null;
  const hasLeftOpenChanges = (refusal?.leftOpenChanges?.length ?? 0) > 0;
  const hasRightOpenChanges = (refusal?.rightOpenChanges?.length ?? 0) > 0;
  const showOpenChangesChoices =
    refusal !== null &&
    (refusal.code === 'open_changes_refused' ||
      refusal.code === 'preserved_changes_lost' ||
      refusal.code === 'open_changes_resolution_failed') &&
    (hasLeftOpenChanges || hasRightOpenChanges);
  const needsOverwrite = refusal?.code === 'output_exists';

  const sameFileSelected = diskCompare === null && left.length > 0 && left === right;
  const canSubmit =
    !isComparing &&
    (diskCompare !== null || (files.length + sentFiles.length >= 2 && files.length >= 1 && left.length > 0 && right.length > 0 && !sameFileSelected)) &&
    (!showOpenChangesChoices || ((!hasLeftOpenChanges || leftPolicy !== null) && (!hasRightOpenChanges || rightPolicy !== null))) &&
    (!needsOverwrite || overwrite);

  const submitLabel = isComparing
    ? 'Porównywanie…'
    : showOpenChangesChoices || needsOverwrite
      ? 'Porównaj ponownie'
      : diskCompare
        ? 'Porównaj z dyskiem'
        : 'Porównaj wersje';

  return (
    <div
      ref={dialogRef}
      role="dialog"
      aria-modal="true"
      aria-labelledby="compare-modal-title"
      className="fixed inset-0 z-50 bg-scrim flex items-center justify-center p-4"
    >
      <div className="w-full max-w-2xl max-h-[90vh] bg-card border border-rule rounded-[12px] shadow-dialog flex flex-col overflow-hidden">
        <div className="px-6 py-4 border-b border-rule flex items-center justify-between gap-4 shrink-0">
          <div className="flex items-center gap-2">
            <GitCompareArrows className="w-4 h-4 text-muted" aria-hidden="true" />
            <h2 id="compare-modal-title" className="text-dialog-title font-medium text-heading">
              {diskCompare ? 'Porównaj z wersją na dysku (redline)' : 'Porównaj wersje'}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Zamknij okno porównania"
            className="p-2 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            if (canSubmit) onSubmit();
          }}
          className="flex-1 min-h-0 flex flex-col overflow-hidden"
        >
          <div className="flex-1 overflow-y-auto p-6 space-y-5 text-ui">
            {diskCompare ? (
              <div className="space-y-3">
                <div className="p-3 bg-surface border border-rule rounded-ui space-y-1 text-label">
                  <div>
                    <span className="font-medium text-ink">Wersja A: </span>
                    <span className="text-muted">{diskCompare.sessionLabel}</span>
                  </div>
                  <div>
                    <span className="font-medium text-ink">Wersja B: </span>
                    <span className="text-muted">{diskCompare.diskLabel}</span>
                  </div>
                </div>
                {expectedOutputName && (
                  <p className="text-label text-muted">
                    Plik wynikowy:{' '}
                    <span className="font-mono text-ink">{expectedOutputName}</span>
                  </p>
                )}
              </div>
            ) : files.length === 0 || files.length + sentFiles.length < 2 ? (
              <p className="text-label text-muted">
                W katalogu roboczym potrzebne są co najmniej dwa oryginalne pliki .docx do porównania.
              </p>
            ) : (
              <div className="space-y-4">
                <div className="space-y-1.5">
                  <label htmlFor="compare-left-select" className="block text-label font-medium text-ink">
                    Wersja A (starsza)
                  </label>
                  <select
                    id="compare-left-select"
                    value={left}
                    disabled={isComparing}
                    onChange={(e) => onChangeLeft(e.target.value)}
                    className="w-full px-3 py-2 field text-ui"
                  >
                    <option value="">Wybierz plik…</option>
                    {files.map((f) => (
                      <option key={f.relativePath} value={f.relativePath}>
                        {f.fileName}
                      </option>
                    ))}
                    {sentFiles.length > 0 && (
                      <optgroup label="Wersje wysłane (.final / .klient)">
                        {sentFiles.map((f) => (
                          <option key={f.relativePath} value={f.relativePath}>
                            {f.fileName}
                          </option>
                        ))}
                      </optgroup>
                    )}
                  </select>
                </div>

                <div className="space-y-1.5">
                  <label htmlFor="compare-right-select" className="block text-label font-medium text-ink">
                    Wersja B (nowsza)
                  </label>
                  <select
                    id="compare-right-select"
                    value={right}
                    disabled={isComparing}
                    onChange={(e) => onChangeRight(e.target.value)}
                    className="w-full px-3 py-2 field text-ui"
                  >
                    <option value="">Wybierz plik…</option>
                    {files.map((f) => (
                      <option key={f.relativePath} value={f.relativePath}>
                        {f.fileName}
                      </option>
                    ))}
                  </select>
                </div>

                {sameFileSelected && (
                  <p role="status" data-testid="compare-same-file-hint" className="text-label text-check">
                    Wersja A i Wersja B wskazują ten sam plik — wybierz dwie różne wersje dokumentu, aby uruchomić porównanie.
                  </p>
                )}

                {expectedOutputName && !sameFileSelected && (
                  <p className="text-label text-muted">
                    Plik wynikowy:{' '}
                    <span className="font-mono text-ink">{expectedOutputName}</span>
                  </p>
                )}
              </div>
            )}

            {isComparing && (
              <div
                role="status"
                className="p-4 bg-surface border border-rule rounded-ui flex items-center gap-2.5 text-label text-ink"
              >
                <Loader2 className="w-4 h-4 text-muted animate-spin shrink-0" aria-hidden="true" />
                <span>Trwa porównywanie wersji… Możesz zamknąć to okno i dalej pracować z dokumentem.</span>
              </div>
            )}

            {error && (
              <div
                role="alert"
                className="p-4 bg-danger-soft border border-danger-strong rounded-ui text-label text-danger"
              >
                {error}
              </div>
            )}

            {refusal && (
              <div className="space-y-4">
                <div
                  role="alert"
                  className="p-4 bg-danger-soft border border-danger-strong rounded-ui flex items-start gap-2.5 text-label text-danger"
                >
                  <AlertTriangle className="w-4 h-4 text-danger shrink-0 mt-0.5" aria-hidden="true" />
                  <p>{formatCompareRefusalReason(refusal)}</p>
                </div>

                {showOpenChangesChoices && (
                  <div className="space-y-3">
                    {/* QA R4 round 3: tracked changes are already the differences; the comparison is for silent ones. */}
                    <p data-testid="compare-open-changes-hint" className="text-label text-muted">
                      Zmiany śledzone drugiej strony najwygodniej rozstrzygnąć po otwarciu jej pliku (panel zmian). Porównanie służy do wykrycia zmian wprowadzonych bez śledzenia: wybierz „odrzuć je”, aby zobaczyć tylko takie ciche zmiany, albo „przyjmij je”, aby porównać tekst po ich przyjęciu.
                    </p>
                    {hasLeftOpenChanges && (
                      <fieldset className="p-3.5 border border-edge rounded-ui space-y-2 text-label">
                        <legend className="px-1 font-medium text-ink">
                          {`Wersja A (${leftFileName}) — otwarte zmiany:`}
                        </legend>
                        {OPEN_CHANGE_CHOICES.map((choice) => (
                          <label key={choice.value} className="flex items-center gap-2 cursor-pointer text-ink">
                            <input
                              type="radio"
                              name="compare-policy-left"
                              value={choice.value}
                              disabled={isComparing}
                              checked={leftPolicy === choice.value}
                              onChange={() => onChangeLeftPolicy(choice.value)}
                              className="accent-primary"
                            />
                            <span>{choice.label}</span>
                          </label>
                        ))}
                      </fieldset>
                    )}

                    {hasRightOpenChanges && (
                      <fieldset className="p-3.5 border border-edge rounded-ui space-y-2 text-label">
                        <legend className="px-1 font-medium text-ink">
                          {`Wersja B (${rightFileName}) — otwarte zmiany:`}
                        </legend>
                        {OPEN_CHANGE_CHOICES.map((choice) => (
                          <label key={choice.value} className="flex items-center gap-2 cursor-pointer text-ink">
                            <input
                              type="radio"
                              name="compare-policy-right"
                              value={choice.value}
                              disabled={isComparing}
                              checked={rightPolicy === choice.value}
                              onChange={() => onChangeRightPolicy(choice.value)}
                              className="accent-primary"
                            />
                            <span>{choice.label}</span>
                          </label>
                        ))}
                      </fieldset>
                    )}
                  </div>
                )}

                {needsOverwrite && (
                  <label className="flex items-start gap-2 p-3.5 border border-edge rounded-ui text-label text-ink cursor-pointer">
                    <input
                      type="checkbox"
                      checked={overwrite}
                      disabled={isComparing}
                      onChange={(e) => onChangeOverwrite(e.target.checked)}
                      className="mt-0.5 accent-primary"
                    />
                    <span>{`Nadpisz istniejący plik ${refusal.outputFileName ?? expectedOutputName}`}</span>
                  </label>
                )}
              </div>
            )}

            {result && result.ok && (
              <div className="p-4 bg-confirm-soft border border-confirm-strong rounded-ui space-y-3 text-label">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-medium text-confirm flex items-center gap-1.5">
                    <CheckCircle2 className="w-4 h-4 text-confirm" aria-hidden="true" />
                    <span>{`Zapisano: ${result.outputFileName}`}</span>
                  </span>
                  <span className="font-mono text-confirm tabular-nums">
                    {(result.sizeBytes / 1024).toFixed(1)} KB
                  </span>
                </div>

                <div className="text-confirm space-y-1">
                  {result.report.summary.map((sentence) => (
                    <p key={sentence}>{sentence}</p>
                  ))}
                </div>

                <div className="pt-1 flex flex-wrap items-center gap-2">
                  {result.report.previewUnavailable && (
                    <p role="status" data-testid="redline-preview-unavailable" className="w-full text-label text-check">{result.report.previewUnavailable}</p>
                  )}
                  {onOpenRedlinePreview && !result.report.previewUnavailable && (
                    <button
                      type="button"
                      disabled={isOpeningRedline}
                      data-testid="open-redline-preview-btn"
                      onClick={() => onOpenRedlinePreview(result.outputFileName)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium text-on-primary bg-confirm hover:bg-primary rounded-ui transition-colors disabled:opacity-50"
                    >
                      <Eye className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>{isOpeningRedline ? 'Otwieranie podglądu…' : 'Otwórz podgląd w oknie'}</span>
                    </button>
                  )}
                  <a
                    href={result.downloadUrl}
                    download={result.outputFileName}
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-label font-medium rounded-ui transition-colors ${
                      onOpenRedlinePreview
                        ? 'action-secondary'
                        : 'text-on-primary bg-confirm hover:bg-primary'
                    }`}
                  >
                    <Download className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>{`Pobierz ${result.outputFileName}`}</span>
                  </a>
                </div>
              </div>
            )}
          </div>

          <div className="px-6 py-3 border-t border-rule bg-surface shrink-0 flex items-center justify-end gap-2.5">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-label font-medium text-ink hover:bg-selected rounded-ui transition-colors"
            >
              Zamknij
            </button>
            <button
              type="submit"
              disabled={!canSubmit}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-label font-medium action-primary transition-colors"
            >
              <GitCompareArrows className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{submitLabel}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
