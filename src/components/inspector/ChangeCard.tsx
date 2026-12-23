import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import { memo } from 'react';
import { AlertTriangle, ArrowUpRight, Check, X } from 'lucide-react';
import { isChangeActionAvailable, type TrackedChangeSummary } from '../../core/types';
import { emptyChangeDescription, trackedChangePlaceholder } from '../../core/legal-audit';
import { changeReason, verificationText } from './inspector-format';
import { authorLabel, t, tm, useLang } from '../../i18n';

interface ChangeCardProps {
  change: TrackedChangeSummary;
  isSelected: boolean;
  editorHasFocus: boolean;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
}

function ChangeCardImpl({
  change,
  isSelected,
  editorHasFocus,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
}: ChangeCardProps) {
  useLang(); // memo: re-render when the interface language changes
  const anchorLabel = useAnchorLabeler();
  const isAssistant = change.author === 'Asystent';
  const placeholder = tm(trackedChangePlaceholder(change) ?? emptyChangeDescription(change));
  return (
                  <div
                    data-change-id={change.changeId}
                    data-selected={isSelected ? 'true' : 'false'}
                    aria-current={isSelected ? 'true' : undefined}
                    onClick={(e) => {
                      if ((e.target as HTMLElement).closest('button, a, input, select, textarea')) return;
                      onJumpToAnchor(change.anchorId, change.changeId);
                    }}
                    className={`px-3 py-2.5 rounded-ui border transition-colors cursor-pointer ${
                      isSelected
                        ? 'bg-surface border-edge'
                        : 'bg-paper hover:bg-surface border-rule'
                    }`}
                  >
                    {/* Gdzie + Autor + Flag */}
                    <div className="flex items-start justify-between gap-2">
                      <button
                        type="button"
                        disabled={!change.anchorId}
                        onClick={() => onJumpToAnchor(change.anchorId, change.changeId)}
                        title={change.anchorId ? humanLocationLabel(change.locationLabel, change.anchorId, anchorLabel) : undefined}
                        data-anchor-id={change.anchorId || undefined}
                        className="text-left group flex-1 min-w-0 rounded-ui"
                      >
                        <div className="flex items-center flex-wrap gap-x-1.5 gap-y-0.5 text-meta text-muted">
                          <span
                            className={`trop-dot ${isAssistant ? 'bg-check-dot' : 'bg-neutral-dot'}`}
                            aria-hidden="true"
                          />
                          <span className="font-medium text-heading group-enabled:group-hover:underline">
                            {humanLocationLabel(change.locationLabel, change.anchorId, anchorLabel)}
                          </span>
                          <span aria-hidden="true">·</span>
                          <span className={isAssistant ? 'text-check font-medium' : ''}>
                            {authorLabel(change.author)}
                          </span>
                          {change.approved && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span
                                data-testid="change-approved"
                                title={t('Przyjęta przez Ciebie. W wersji dla klienta zostaje zmianą śledzoną pod Twoim nazwiskiem; w wersji czystej trafi do tekstu.')}
                                className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui bg-selected text-ink border border-rule font-medium"
                              >
                                <Check className="w-3 h-3 shrink-0" aria-hidden="true" />{t('przyjęta · trafi do klienta jako zmiana')}</span>
                            </>
                          )}
                          {change.needsVerification && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui bg-check-soft text-check border border-check-strong/70 font-medium">
                                <AlertTriangle className="w-3 h-3 shrink-0" aria-hidden="true" />{t('do sprawdzenia')}</span>
                            </>
                          )}
                        </div>
                      </button>
                      {change.anchorId && (
                        <button
                          type="button"
                          onClick={() => onJumpToAnchor(change.anchorId, change.changeId)}
                          aria-label={t`Przejdź do miejsca w dokumencie: ${humanLocationLabel(change.locationLabel, change.anchorId, anchorLabel)}`}
                          data-anchor-id={change.anchorId}
                          title={t('Przewiń dokument do tego miejsca')}
                          className="p-1 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors shrink-0"
                        >
                          <ArrowUpRight className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      )}
                    </div>

                    {/* Co (Diff preview) */}
                    <div className="mt-1.5 space-y-1 text-label doc-prose leading-[1.5]">
                      {change.oldText && (
                        <p className={`text-danger px-2 py-0.5 rounded-ui line-through ${isSelected ? 'bg-danger-soft' : 'bg-danger-soft/75'}`}>
                          {change.oldText}
                        </p>
                      )}
                      {change.newText ? (
                        <p className={`text-confirm px-2 py-0.5 rounded-ui ${isSelected ? 'bg-confirm-soft' : 'bg-confirm-soft/75'}`}>
                          {change.kind === 'insert_paragraph' && (
                            <span className="font-sans text-meta font-medium text-confirm mr-1.5">{t('Nowy akapit:')}</span>
                          )}
                          {change.newText}
                        </p>
                      ) : placeholder ? (
                        <p className="font-sans text-meta text-danger italic">
                          {placeholder}
                        </p>
                      ) : null}
                    </div>

                    {/* Dlaczego + podstawa prawna */}
                    {change.reason && (
                      <p className="mt-1.5 text-meta text-muted leading-relaxed">
                        <span className="font-medium text-ink">{t('Dlaczego:')}{' '}</span>
                        {changeReason(change.reason)}
                      </p>
                    )}

                    {(change.legalBasis.length > 0 || change.detectedCitations.length > 0) && (
                      <p className="mt-1 text-meta text-check font-mono break-words leading-relaxed">{t('Podstawa:')}{' '}
                        {Array.from(
                          new Set([...change.legalBasis, ...change.detectedCitations])
                        ).join(' · ')}
                      </p>
                    )}

                    {change.verifications && change.verifications.length > 0 && (
                      <div className="mt-1 space-y-1">
                        {change.verifications.map((v, idx) => (
                          <p
                            key={`${change.changeId}_v_${idx}`}
                            className="text-meta text-muted leading-relaxed"
                          >
                            <span className="font-mono text-ink">{v.citation.text}:</span>{' '}
                            <span className="whitespace-break-spaces">{verificationText(v)}</span>
                          </p>
                        ))}
                      </div>
                    )}

                    {/* Przyjmij / Odrzuć — prominent with keyboard hints on active card; calmer but ALWAYS visible on inactive cards */}
                    {change.resolutionMessage ? (
                      <p className="mt-2 text-meta text-danger">{humanLocationLabel(change.resolutionMessage, change.anchorId, anchorLabel)}</p>
                    ) : isSelected ? (
                      <>
                        <div className="mt-2.5 flex items-center gap-1.5">
                          {!change.approved && isChangeActionAvailable(change, 'accept') && (
                            <button
                              type="button"
                              onClick={() => onAcceptChange(change.changeId)}
                              className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-label font-medium text-confirm bg-confirm-soft hover:bg-confirm-strong border border-confirm-strong rounded-ui transition-colors"
                            >
                              <Check className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                              <span>{t('Przyjmij')}</span>
                              <kbd className="ml-0.5 font-mono text-[10px] opacity-65">A</kbd>
                            </button>
                          )}
                          {isChangeActionAvailable(change, 'reject') && (
                            <button
                              type="button"
                              onClick={() => onRejectChange(change.changeId)}
                              className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-label font-medium text-danger bg-card hover:bg-danger-soft border border-edge hover:border-danger-strong rounded-ui transition-colors"
                            >
                              <X className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                              <span>{t('Odrzuć')}</span>
                              <kbd className="ml-0.5 font-mono text-[10px] opacity-65">R</kbd>
                            </button>
                          )}
                        </div>
                        {editorHasFocus && (
                          <p
                            data-testid="editor-focus-hint"
                            className="mt-1.5 text-[11px] leading-4 text-muted"
                          >{t('Kursor w dokumencie — kliknij panel lub naciśnij Esc, aby używać skrótów A / R')}</p>
                        )}
                      </>
                    ) : (
                      <div className="mt-2 flex items-center gap-2 pt-0.5">
                        {!change.approved && isChangeActionAvailable(change, 'accept') && (
                          <button
                            type="button"
                            onClick={() => onAcceptChange(change.changeId)}
                            className="inline-flex items-center gap-1 px-2 py-0.5 text-meta font-medium text-confirm hover:bg-confirm-soft rounded-ui transition-colors"
                          >
                            <Check className="w-3 h-3 shrink-0" aria-hidden="true" />
                            <span>{t('Przyjmij')}</span>
                          </button>
                        )}
                        {isChangeActionAvailable(change, 'reject') && (
                          <button
                            type="button"
                            onClick={() => onRejectChange(change.changeId)}
                            className="inline-flex items-center gap-1 px-2 py-0.5 text-meta font-medium text-danger hover:bg-danger-soft rounded-ui transition-colors"
                          >
                            <X className="w-3 h-3 shrink-0" aria-hidden="true" />
                            <span>{t('Odrzuć')}</span>
                          </button>
                        )}
                      </div>
                    )}
                  </div>
  );
}

export const ChangeCard = memo(ChangeCardImpl);
