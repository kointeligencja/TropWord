import { describeRemainingChanges, type ReviewHandoffExportInfo } from './inspector-format';
import { t } from '../../i18n';

interface HandoffStepsProps {
  trackedChangesCount: number;
  /** How many of the remaining changes belong to the lawyer (author or confirmed alias); defaults to 0. */
  ownChangesCount?: number;
  /** Actionable audit findings (`error + warning`) driving the headline count. */
  auditActionableCount: number;
  auditErrorCount?: number;
  auditWarningCount?: number;
  auditInfoCount?: number;
  exportInfo?: ReviewHandoffExportInfo;
  handoffExportNotices: readonly string[];
  onShowAll: () => void;
  onOpenAudit: () => void;
  onOpenExportModal?: () => void;
}

/** Calm review hand-off card: Zmiany Asystenta → Audyt przed wysłaniem → Eksport. */
export function HandoffSteps({
  trackedChangesCount,
  ownChangesCount = 0,
  auditActionableCount,
  auditErrorCount = 0,
  auditWarningCount = 0,
  auditInfoCount = 0,
  exportInfo,
  handoffExportNotices,
  onShowAll,
  onOpenAudit,
  onOpenExportModal,
}: HandoffStepsProps) {
  const own = Math.min(ownChangesCount, trackedChangesCount);
  const remaining = describeRemainingChanges({ own, foreign: trackedChangesCount - own });
  const breakdown =
    auditErrorCount > 0 && auditWarningCount > 0
      ? t`błędy: ${auditErrorCount} · do oceny: ${auditWarningCount}`
      : auditErrorCount > 0
        ? t`błędy: ${auditErrorCount}`
        : auditWarningCount > 0
          ? t`do oceny: ${auditWarningCount}`
          : '';
  return (
                <div
                  data-testid="review-handoff-card"
                  className="bg-paper border border-rule rounded-ui p-3 space-y-2.5 text-label"
                >
                  {/* Step 1: Zmiany Asystenta */}
                  <div className="space-y-1">
                    <div className="flex items-start gap-2">
                      <span className="font-mono text-meta text-muted shrink-0 leading-5" aria-hidden="true">
                        ✓
                      </span>
                      <div className="min-w-0 flex-1 space-y-1">
                        <p className="font-medium text-heading">
                          {trackedChangesCount > 0
                            ? t('Brak otwartych zmian Asystenta')
                            : t('Brak otwartych propozycji zmian')}
                        </p>
                        <p className="text-meta text-muted leading-relaxed">
                          {trackedChangesCount > 0
                            ? t`Zmiany Asystenta rozstrzygnięte · zostało: ${remaining.summary}. ${remaining.hint}`
                            : t('Wszystkie zmiany zostały rozstrzygnięte.')}
                        </p>
                        {trackedChangesCount > 0 && (
                          <button
                            type="button"
                            onClick={() => onShowAll()}
                            className="inline-flex items-center px-2 py-0.5 text-meta font-medium action-secondary transition-colors"
                          >
                            {t`Pokaż Wszystkie (${trackedChangesCount})`}
                          </button>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Step 2: Audyt przed wysłaniem */}
                  <div className="pt-2.5 border-t border-rule flex items-start justify-between gap-2">
                    <div className="min-w-0 space-y-0.5">
                      <p className="font-medium text-heading">{t('Audyt przed wysłaniem')}</p>
                      <p className="text-meta text-muted tabular-nums">
                        {auditActionableCount === 0
                          ? auditInfoCount > 0
                            ? t`Brak błędów i uwag do oceny · informacyjne: ${auditInfoCount}`
                            : t('Brak błędów i uwag do oceny')
                          : breakdown
                            ? t`Do sprawdzenia w audycie: ${auditActionableCount} (${breakdown})`
                            : t`Do sprawdzenia w audycie: ${auditActionableCount}`}
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={onOpenAudit}
                      className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors shrink-0"
                    >{t('Otwórz audyt')}</button>
                  </div>

                  {/* Step 3: Eksport */}
                  <div className="pt-2.5 border-t border-rule space-y-1.5">
                    <p className="font-medium text-heading">{t('Eksport')}</p>
                    {exportInfo && !exportInfo.ready ? (
                      <p className="text-meta text-muted">{t('Sprawdzam warunki eksportu…')}</p>
                    ) : handoffExportNotices.length > 0 ? (
                      <ul className="space-y-0.5 text-meta text-muted">
                        {handoffExportNotices.map((item) => (
                          <li key={item}>· {item}</li>
                        ))}
                      </ul>
                    ) : (
                      <p className="text-meta text-muted">{t('Gotowe do wygenerowania pliku .klient.docx lub .final.docx.')}</p>
                    )}
                    {onOpenExportModal && (
                      <button
                        type="button"
                        data-testid="handoff-export-btn"
                        aria-label={t('Otwórz okno eksportu')}
                        onClick={onOpenExportModal}
                        className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors"
                      >{t('Eksportuj dla klienta')}</button>
                    )}
                  </div>
                </div>
  );
}
