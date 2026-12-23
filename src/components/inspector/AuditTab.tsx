import { useMemo, useState } from 'react';
import { ArrowUpRight, ChevronDown, ChevronRight, Scale } from 'lucide-react';
import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import { isActionableAuditFinding } from '../../core/legal-audit';
import type {
  AuditCheckType,
  LegalAuditFinding,
  LegalAuditOptions,
  LegalAuditReport,
  LegalAuditRuleId,
} from '../../core/types';
import { formatCheckBadge } from './inspector-format';
import { countText, msg, t, tm } from '../../i18n';

interface AuditTabProps {
  audit: LegalAuditReport | null;
  allAuditFindings: LegalAuditFinding[];
  visibleFindings: LegalAuditFinding[];
  auditFilter: 'all' | AuditCheckType;
  onChangeAuditFilter: (filter: 'all' | AuditCheckType) => void;
  auditIncludeOrphanSpaces: boolean;
  onChangeAuditIncludeOrphanSpaces: (value: boolean) => void;
  onRunAudit: (options?: LegalAuditOptions) => void;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
}

const TYPOGRAPHY_GROUP_LABELS: Partial<Record<LegalAuditRuleId, string>> = {
  typography_double_space: msg('Podwójne spacje'),
  typography_dash: msg('Łącznik (-) zamiast półpauzy (–)'),
  typography_quotes: msg('Cudzysłowy proste zamiast polskich („…”)'),
  typography_orphans: msg('Brak twardych spacji po spójnikach'),
};

function isTypographyRule(ruleId?: LegalAuditRuleId): ruleId is LegalAuditRuleId {
  return Boolean(ruleId && ruleId in TYPOGRAPHY_GROUP_LABELS);
}

function formatParagraphCount(count: number): string {
  return countText(count, 'akapit', 'akapity', 'akapitów');
}

/** Audit tab body: category pills, options, actionable findings on top, collapsed Informacyjne i typografia accordion below. */
export function AuditTab({
  audit,
  allAuditFindings,
  visibleFindings,
  auditFilter,
  onChangeAuditFilter,
  auditIncludeOrphanSpaces,
  onChangeAuditIncludeOrphanSpaces,
  onRunAudit,
  onJumpToAnchor,
}: AuditTabProps) {
  const anchorLabel = useAnchorLabeler();
  const [infoExpanded, setInfoExpanded] = useState(false);
  const [expandedTypoRules, setExpandedTypoRules] = useState<Record<string, boolean>>({});

  const categoryCounts = useMemo(() => {
    const actionable = { all: 0, definitions: 0, cross_refs: 0, citations: 0, pre_send: 0 };
    const info = { all: 0, definitions: 0, cross_refs: 0, citations: 0, pre_send: 0 };
    for (const f of allAuditFindings) {
      const bucket = isActionableAuditFinding(f) ? actionable : info;
      bucket.all += 1;
      bucket[f.category] += 1;
    }
    return { actionable, info };
  }, [allAuditFindings]);

  const { actionableFindings, infoFindings, groupedTypography, regularInfoFindings } = useMemo(() => {
    const actionable: LegalAuditFinding[] = [];
    const info: LegalAuditFinding[] = [];
    for (const f of visibleFindings) {
      if (isActionableAuditFinding(f)) actionable.push(f);
      else info.push(f);
    }
    actionable.sort((a, b) => (a.severity === 'error' ? 0 : 1) - (b.severity === 'error' ? 0 : 1));
    const typoBuckets = new Map<LegalAuditRuleId, LegalAuditFinding[]>();
    const regular: LegalAuditFinding[] = [];
    for (const f of info) {
      if (isTypographyRule(f.ruleId)) {
        const list = typoBuckets.get(f.ruleId) ?? [];
        list.push(f);
        typoBuckets.set(f.ruleId, list);
      } else {
        regular.push(f);
      }
    }
    return {
      actionableFindings: actionable,
      infoFindings: info,
      groupedTypography: Array.from(typoBuckets.entries()),
      regularInfoFindings: regular,
    };
  }, [visibleFindings]);

  const reviewSuppressed = audit?.summary.reviewSuppressed ?? 0;

  const renderFindingCard = (finding: LegalAuditFinding) => {
    const isProblem = finding.severity === 'error';
    const isCheck = finding.severity === 'warning';
    const isCosmetic = !isProblem && !isCheck && isTypographyRule(finding.ruleId);

    const severityLabel = finding.isAutoNumberedUnchecked
      ? t('Niesprawdzone · numeracja automatyczna')
      : isProblem
        ? t('Błąd')
        : isCheck
          ? t('Do oceny')
          : isCosmetic
            ? t('Kosmetyka')
            : t('Informacja');

    const severityClass = isProblem
      ? 'text-danger'
      : isCheck
        ? 'text-check'
        : 'text-neutral';

    const dotClass = isProblem
      ? 'bg-danger-dot'
      : isCheck
        ? 'bg-check-dot'
        : 'bg-neutral-dot';

    return (
      <button
        key={finding.id}
        type="button"
        data-audit-finding-id={finding.id}
        data-audit-category={finding.category}
        onClick={() => onJumpToAnchor(finding.anchorId)}
        className="w-full text-left px-3 py-2.5 border border-rule rounded-ui bg-paper hover:bg-surface transition-colors block"
      >
        <div className="flex items-center justify-between gap-2 text-meta">
          <div className="flex items-center gap-1.5 min-w-0">
            <span className={`trop-dot ${dotClass}`} aria-hidden="true" />
            <span className={`font-medium shrink-0 ${severityClass}`}>
              {severityLabel}
            </span>
            <span className="text-control" aria-hidden="true">
              ·
            </span>
            <span
              className="font-mono text-muted truncate"
              title={humanLocationLabel(finding.locationLabel, finding.anchorId, anchorLabel)}
              data-anchor-id={finding.anchorId}
            >
              {humanLocationLabel(finding.locationLabel, finding.anchorId, anchorLabel)}
            </span>
          </div>
          <ArrowUpRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
        </div>

        <p className="mt-1 text-label font-medium text-heading leading-snug">
          {tm(finding.title)}
        </p>
        <p className="mt-0.5 text-meta text-muted leading-relaxed whitespace-break-spaces">
          {tm(finding.description)}
        </p>
        {finding.why && (
          <p className="mt-1 text-meta text-muted leading-relaxed">
            <span className="font-medium text-ink">{t('Dlaczego:')}{' '}</span>
            {tm(finding.why)}
          </p>
        )}
        {finding.excerpt && (
          <p className="mt-1 text-meta text-muted doc-prose italic line-clamp-2">
            {finding.excerpt}
          </p>
        )}
        {finding.verification && finding.verification.checks.length > 0 && (
          <p className="mt-1 font-mono text-meta text-muted">
            {finding.verification.checks.map(formatCheckBadge).join(' · ')}
          </p>
        )}
        {!finding.verification && finding.needsVerification && (
          <p className="mt-1 inline-flex items-center gap-1.5 text-meta text-gap font-medium">
            <span className="trop-dot bg-gap-dot" aria-hidden="true" />
            <span>{t('do sprawdzenia: nic nie sprawdzono')}</span>
          </p>
        )}
      </button>
    );
  };

  const polishDocument = audit?.documentLanguage !== 'other';

  return (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          {/* Slim Row 2: All 5 category pills (actionable counts matching Audyt badge) + orphan option */}
          <div className="shrink-0 px-3 py-2 bg-bar border-b border-rule space-y-1.5">
            <div className="flex flex-wrap items-center gap-1.5">
              {(
                [
                  { key: 'all', label: t('Wszystkie') },
                  { key: 'definitions', label: t('Definicje') },
                  { key: 'cross_refs', label: t('Odesłania') },
                  { key: 'citations', label: t('Cytowania') },
                  { key: 'pre_send', label: t('Przed wysłaniem') },
                ] as const
              ).filter((tab) => polishDocument || tab.key === 'all').map((tab) => {
                const count = categoryCounts.actionable[tab.key];
                const infoCount = categoryCounts.info[tab.key];
                const title =
                  infoCount > 0
                    ? t`${tab.label}: ${count} do sprawdzenia, ${infoCount} informacyjnych (zwinięte na dole)`
                    : t`${tab.label}: ${count} do sprawdzenia`;
                return (
                  <button
                    key={tab.key}
                    type="button"
                    data-testid={`audit-filter-${tab.key}`}
                    title={title}
                    onClick={() => onChangeAuditFilter(tab.key)}
                    className={`px-2 py-0.5 text-[11px] leading-4 font-medium rounded-full border transition-colors tabular-nums whitespace-nowrap focus-visible:outline-[1.5px] focus-visible:outline-offset-1 ${
                      auditFilter === tab.key
                        ? 'bg-primary text-on-primary border-primary'
                        : 'bg-paper text-muted border-rule hover:bg-surface hover:text-ink'
                    }`}
                  >
                    {tab.label} ({count})
                  </button>
                );
              })}
            </div>

            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-muted">
              {polishDocument && <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={auditIncludeOrphanSpaces}
                  onChange={(e) => {
                    const next = e.target.checked;
                    onChangeAuditIncludeOrphanSpaces(next);
                    onRunAudit({ includeOrphanSpaces: next });
                  }}
                  data-testid="audit-orphan-spaces-toggle"
                  className="w-3.5 h-3.5 rounded-ui accent-[var(--primary)] shrink-0"
                />
                <span>{t('Sprawdzaj spójniki (twarde spacje)')}</span>
              </label>}
            </div>
          </div>

          <div className="flex-1 overflow-y-auto px-2.5 py-2 space-y-2">
            {!polishDocument && (
              <p data-testid="audit-language-note" className="px-3 py-2 bg-surface border border-rule rounded-ui text-meta text-ink leading-relaxed">
                {t('Ten dokument nie jest po polsku, więc audyt sprawdza tylko: puste pola szablonu, podwójne spacje, linki, emoji i ukryte znaki. Definicji, odesłań, cytowań i ról stron nie sprawdzono.')}
              </p>
            )}
            {/* ADR-043 factual cross-reference coverage sentence */}
            {polishDocument && audit?.crossRefSummary &&
              (auditFilter === 'all' || auditFilter === 'cross_refs') && (
                <div className="px-3 py-2 bg-surface border border-rule rounded-ui text-meta text-ink leading-relaxed">
                  <span className="font-medium text-heading">{t('Odesłania:')}{' '}</span>
                  <span>{tm(audit.crossRefSummary.summarySentence)}</span>
                </div>
              )}

            {/* Calm review-mode typography note */}
            {audit?.mode === 'review' &&
              reviewSuppressed > 0 &&
              (auditFilter === 'all' || auditFilter === 'pre_send') && (
                <p
                  data-testid="audit-review-suppressed-note"
                  className="px-3 py-1.5 bg-surface/70 border border-rule rounded-ui text-[11px] text-muted leading-relaxed"
                >{t('Tryb „Recenzja umowy”: pominięto')}{' '}
                  {countText(
                    reviewSuppressed,
                    'uwagę typograficzną',
                    'uwagi typograficzne',
                    'uwag typograficznych',
                  )}{' '}{t('w tekście drugiej strony (program sprawdza tylko Twoje propozycje).')}</p>
              )}

            {actionableFindings.length === 0 ? (
              <div className="px-4 py-6 text-center space-y-1.5">
                <Scale className="w-5 h-5 text-confirm mx-auto" aria-hidden="true" />
                <p className="text-ui font-medium text-heading">
                  {infoFindings.length > 0 ? t('Brak błędów i uwag do oceny') : t('Brak wykrytych uwag')}
                </p>
                <p className="text-label text-muted">
                  {infoFindings.length > 0
                    ? t('W tej kategorii nie znaleziono błędów ani ostrzeżeń. Pozostałe informacje są zwinięte poniżej.')
                    : t('W wybranej kategorii nie znaleziono niespójności w aktualnej rewizji dokumentu.')}
                </p>
              </div>
            ) : (
              actionableFindings.map(renderFindingCard)
            )}

            {/* Collapsed advisory & grouped typography drawer */}
            {infoFindings.length > 0 && (
              <details
                data-testid="audit-info-accordion"
                open={infoExpanded}
                onToggle={(e) => setInfoExpanded((e.currentTarget as HTMLDetailsElement).open)}
                className="pt-1 space-y-1.5"
              >
                <summary
                  data-testid="audit-info-accordion-toggle"
                  className="list-none cursor-pointer w-full px-2.5 py-1.5 rounded-ui border border-rule bg-surface/65 hover:bg-surface text-meta text-muted flex items-center justify-between gap-2 transition-colors [&::-webkit-details-marker]:hidden"
                >
                  <span className="inline-flex items-center gap-1.5 min-w-0">
                    {infoExpanded ? (
                      <ChevronDown className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                    ) : (
                      <ChevronRight className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                    )}
                    <span className="truncate font-medium text-ink">{t('Informacyjne i typografia (')}{infoFindings.length})
                    </span>
                  </span>
                  <span className="text-[11px] shrink-0">
                    {infoExpanded ? t('Ukryj') : t('Pokaż')}
                  </span>
                </summary>

                <div className="space-y-1.5 pt-1.5">
                  {groupedTypography.map(([ruleId, items]) => {
                    const isRuleOpen = Boolean(expandedTypoRules[ruleId]);
                    const groupLabel = t(TYPOGRAPHY_GROUP_LABELS[ruleId] ?? ruleId);
                    return (
                      <div
                        key={ruleId}
                        data-testid={`audit-typo-group-${ruleId}`}
                        className="border border-rule rounded-ui bg-paper overflow-hidden"
                      >
                        <button
                          type="button"
                          aria-expanded={isRuleOpen}
                          onClick={() =>
                            setExpandedTypoRules((prev) => ({ ...prev, [ruleId]: !prev[ruleId] }))
                          }
                          className="w-full px-3 py-2 text-left hover:bg-surface transition-colors flex items-center justify-between gap-2 text-meta"
                        >
                          <span className="inline-flex items-center gap-1.5 min-w-0">
                            <span className="trop-dot bg-neutral-dot shrink-0" aria-hidden="true" />
                            <span className="font-medium text-heading truncate">{groupLabel}</span>
                            <span className="text-muted tabular-nums shrink-0">
                              · {formatParagraphCount(items.length)}
                            </span>
                          </span>
                          {isRuleOpen ? (
                            <ChevronDown className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                          ) : (
                            <ChevronRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                          )}
                        </button>
                        {isRuleOpen && (
                          <div className="divide-y divide-rule border-t border-rule">
                            {items.map((item) => (
                              <button
                                key={item.id}
                                type="button"
                                data-audit-finding-id={item.id}
                                data-audit-category={item.category}
                                onClick={() => onJumpToAnchor(item.anchorId)}
                                className="w-full px-3 py-2 text-left hover:bg-surface/70 transition-colors flex items-start justify-between gap-2 text-meta"
                              >
                                <div className="min-w-0 flex-1">
                                  <span className="font-mono text-muted">
                                    {humanLocationLabel(item.locationLabel, item.anchorId, anchorLabel)}
                                  </span>
                                  <p className="text-ink leading-snug">{tm(item.title)}</p>
                                  {item.excerpt && (
                                    <p className="mt-0.5 text-muted doc-prose italic line-clamp-1">
                                      {item.excerpt}
                                    </p>
                                  )}
                                </div>
                                <ArrowUpRight className="w-3.5 h-3.5 text-muted shrink-0 mt-0.5" aria-hidden="true" />
                              </button>
                            ))}
                          </div>
                        )}
                      </div>
                    );
                  })}

                  {regularInfoFindings.map(renderFindingCard)}
                </div>
              </details>
            )}
          </div>
        </div>
  );
}
