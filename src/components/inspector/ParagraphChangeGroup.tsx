import { memo } from 'react';
import { AlertTriangle, ArrowUpRight, Check, X } from 'lucide-react';
import { isChangeActionAvailable, type TrackedChangeSummary } from '../../core/types';
import { emptyChangeDescription, trackedChangePlaceholder } from '../../core/legal-audit';
import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import { changeReason, verificationText } from './inspector-format';
import { authorLabel, countText, t, tm, useLang } from '../../i18n';

interface ParagraphChangeGroupProps {
  anchorId: string;
  locationLabel: string;
  changes: readonly TrackedChangeSummary[];
  activeChangeId: string | null;
  editorHasFocus: boolean;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
}

/**
 * Groups 2+ consecutive visible tracked changes sharing the same paragraph under one calm header,
 * while keeping exact per-change `data-change-id` fidelity and individual Accept/Reject actions.
 */
function ParagraphChangeGroupImpl({
  anchorId,
  locationLabel,
  changes,
  activeChangeId,
  editorHasFocus,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
}: ParagraphChangeGroupProps) {
  useLang(); // memo: re-render when the interface language changes
  const anchorLabel = useAnchorLabeler();
  const displayLoc = humanLocationLabel(locationLabel, anchorId, anchorLabel);
  const uniqueAuthors = Array.from(new Set(changes.map((c) => c.author).filter(Boolean)));
  const singleAuthor = uniqueAuthors.length === 1 ? uniqueAuthors[0] : null;
  const hasAssistant = uniqueAuthors.includes('Asystent');

  return (
    <div
      data-testid="paragraph-change-group"
      data-anchor-id={anchorId || undefined}
      className="rounded-ui border border-rule bg-paper overflow-hidden"
    >
      {/* Shared paragraph header */}
      <div className="px-3 py-1.5 bg-surface/65 border-b border-rule flex items-center justify-between gap-2">
        <button
          type="button"
          disabled={!anchorId}
          onClick={() => onJumpToAnchor(anchorId, changes[0]?.changeId)}
          title={displayLoc}
          className="text-left min-w-0 flex-1 flex items-center flex-wrap gap-x-1.5 gap-y-0.5 text-meta text-muted group"
        >
          <span
            className={`trop-dot ${hasAssistant ? 'bg-check-dot' : 'bg-neutral-dot'}`}
            aria-hidden="true"
          />
          <span className="font-medium text-heading group-enabled:group-hover:underline truncate">
            {displayLoc}
          </span>
          <span aria-hidden="true">·</span>
          <span className="tabular-nums">{countText(changes.length, 'zmiana', 'zmiany', 'zmian')}</span>
          {singleAuthor ? (
            <>
              <span aria-hidden="true">·</span>
              <span className={singleAuthor === 'Asystent' ? 'text-check font-medium truncate' : 'truncate'}>
                {authorLabel(singleAuthor)}
              </span>
            </>
          ) : uniqueAuthors.length > 1 ? (
            <>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">{uniqueAuthors.length}{' '}{t('autorów')}</span>
            </>
          ) : null}
        </button>
        {anchorId && (
          <button
            type="button"
            onClick={() => onJumpToAnchor(anchorId, changes[0]?.changeId)}
            aria-label={t`Przejdź do miejsca w dokumencie: ${displayLoc}`}
            title={t('Przewiń dokument do tego akapitu')}
            className="p-0.5 text-muted hover:text-ink hover:bg-selected rounded-ui transition-colors shrink-0"
          >
            <ArrowUpRight className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        )}
      </div>

      {/* Individual revisions inside the paragraph */}
      <div className="divide-y divide-rule">
        {changes.map((change) => {
          const isSelected = activeChangeId === change.changeId;
          const isAssistant = change.author === 'Asystent';
          const placeholder = tm(trackedChangePlaceholder(change) ?? emptyChangeDescription(change));
          const canAccept = isChangeActionAvailable(change, 'accept');
          const canReject = isChangeActionAvailable(change, 'reject');
          const isCompact =
            !isSelected &&
            !change.reason &&
            change.legalBasis.length === 0 &&
            change.verifications.length === 0 &&
            !change.resolutionMessage &&
            change.oldText.length + change.newText.length <= 70;

          return (
            <div
              key={change.changeId}
              data-change-id={change.changeId}
              data-selected={isSelected ? 'true' : 'false'}
              aria-current={isSelected ? 'true' : undefined}
              onClick={(e) => {
                if ((e.target as HTMLElement).closest('button, a, input, select, textarea')) return;
                onJumpToAnchor(change.anchorId, change.changeId);
              }}
              className={`px-3 transition-colors cursor-pointer ${
                isCompact ? 'py-1.5' : 'py-2'
              } ${isSelected ? 'bg-surface' : 'hover:bg-surface/60'}`}
            >
              {/* Per-row badges / multi-author label */}
              {(!singleAuthor || change.approved || change.needsVerification) && (
                <div className="mb-1 flex items-center flex-wrap gap-x-1.5 gap-y-0.5 text-[11px] text-muted">
                  {!singleAuthor && (
                    <span className={isAssistant ? 'text-check font-medium' : ''}>{change.author}</span>
                  )}
                  {change.approved && (
                    <span
                      data-testid="change-approved"
                      title={t('Przyjęta przez Ciebie. W wersji dla klienta zostaje zmianą śledzoną pod Twoim nazwiskiem; w wersji czystej trafi do tekstu.')}
                      className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui bg-selected text-ink border border-rule font-medium"
                    >
                      <Check className="w-3 h-3 shrink-0" aria-hidden="true" />{t('przyjęta')}</span>
                  )}
                  {change.needsVerification && (
                    <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui bg-check-soft text-check border border-check-strong/70 font-medium">
                      <AlertTriangle className="w-3 h-3 shrink-0" aria-hidden="true" />{t('do sprawdzenia')}</span>
                  )}
                </div>
              )}

              {/* Diff row + compact actions when collapsed */}
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0 flex-1 text-label leading-snug doc-prose break-words">
                  {change.oldText && (
                    <span className="line-through text-danger bg-danger-soft/75 px-1 rounded-[3px] mr-1">
                      {change.oldText}
                    </span>
                  )}
                  {change.newText && (
                    <span className="text-confirm bg-confirm-soft/80 px-1 rounded-[3px]">
                      {change.newText}
                    </span>
                  )}
                  {placeholder && !change.oldText && !change.newText && (
                    <span className="text-meta text-muted italic">{placeholder}</span>
                  )}
                </div>

                {isCompact && (canAccept || canReject) && (
                  <div className="inline-flex items-center gap-0.5 shrink-0">
                    {canAccept && (
                      <button
                        type="button"
                        onClick={() => onAcceptChange(change.changeId)}
                        aria-label={t('Przyjmij zmianę')}
                        title={t('Przyjmij zmianę')}
                        className="p-1 text-confirm hover:bg-confirm-soft rounded-ui transition-colors"
                      >
                        <Check className="w-3.5 h-3.5" aria-hidden="true" />
                      </button>
                    )}
                    {canReject && (
                      <button
                        type="button"
                        onClick={() => onRejectChange(change.changeId)}
                        aria-label={t('Odrzuć zmianę')}
                        title={t('Odrzuć zmianę')}
                        className="p-1 text-danger hover:bg-danger-soft rounded-ui transition-colors"
                      >
                        <X className="w-3.5 h-3.5" aria-hidden="true" />
                      </button>
                    )}
                  </div>
                )}
              </div>

              {/* Reason / legal basis / verification details when present */}
              {change.reason && (
                <p className="mt-1 text-meta text-muted leading-relaxed">
                  <span className="font-medium text-ink">{t('Dlaczego:')}{' '}</span>
                  {changeReason(change.reason)}
                </p>
              )}
              {change.legalBasis.length > 0 && (
                <p className="mt-1 text-meta text-muted">
                  <span className="font-medium text-ink">{t('Podstawa:')}{' '}</span>
                  {change.legalBasis.join('; ')}
                </p>
              )}
              {change.verifications.length > 0 && (
                <div className="mt-1 space-y-0.5 text-meta text-muted">
                  {change.verifications.map((v) => (
                    <p key={v.citation.text} className="whitespace-break-spaces">
                      <span className="font-medium text-ink">{v.citation.text}: </span>
                      {verificationText(v)}
                    </p>
                  ))}
                </div>
              )}
              {change.resolutionMessage && (
                <p className="mt-1.5 px-2 py-1 text-meta text-gap bg-gap-soft border border-gap-strong rounded-ui leading-relaxed">
                  {tm(change.resolutionMessage)}
                </p>
              )}

              {/* Full action bar when selected or non-compact */}
              {!isCompact && (canAccept || canReject) && (
                <div className="mt-2 pt-1.5 border-t border-rule/70 flex items-center gap-1.5">
                  {canAccept && (
                    <button
                      type="button"
                      onClick={() => onAcceptChange(change.changeId)}
                      className="flex-1 inline-flex items-center justify-center gap-1 px-2 py-1 text-meta font-medium action-secondary transition-colors"
                    >
                      <Check className="w-3.5 h-3.5 text-confirm shrink-0" aria-hidden="true" />
                      <span>{t('Przyjmij')}</span>
                      {isSelected && !editorHasFocus && (
                        <kbd className="ml-0.5 font-mono text-[10px] text-muted">A</kbd>
                      )}
                    </button>
                  )}
                  {canReject && (
                    <button
                      type="button"
                      onClick={() => onRejectChange(change.changeId)}
                      className="flex-1 inline-flex items-center justify-center gap-1 px-2 py-1 text-meta font-medium action-secondary transition-colors"
                    >
                      <X className="w-3.5 h-3.5 text-danger shrink-0" aria-hidden="true" />
                      <span>{t('Odrzuć')}</span>
                      {isSelected && !editorHasFocus && (
                        <kbd className="ml-0.5 font-mono text-[10px] text-muted">R</kbd>
                      )}
                    </button>
                  )}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

export const ParagraphChangeGroup = memo(ParagraphChangeGroupImpl);
