import { useState } from 'react';
import { humanAnchorLabel, useAnchorLabeler } from '../para-label';
import { MessageSquare } from 'lucide-react';
import type { CommentThread } from '../../core/types';
import type { ReviewScope } from '../review-flow';
import { authorLabel, countText, t } from '../../i18n';

interface CommentsSummaryProps {
  comments: CommentThread[];
  visibleComments: CommentThread[];
  openCommentsCount: number;
  hasTextOrAuthorFilter: boolean;
  scope: ReviewScope;
  lawyerAuthor?: string;
  confirmedAuthorAliases?: readonly string[];
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  /** Lawyer's reply in this thread (the hub writes it under the lawyer's name; other authors' comments stay). */
  onReplyComment?: (commentId: string, body: string) => Promise<void | boolean>;
  onDeleteAssistantThread?: (comment: CommentThread) => void;
  onSetCommentInternal?: (commentId: string, internal: boolean) => void;
}

/** Open comments summary inside the Changes tab. */
export function CommentsSummary({
  comments,
  visibleComments,
  openCommentsCount,
  hasTextOrAuthorFilter,
  scope,
  lawyerAuthor,
  confirmedAuthorAliases,
  onJumpToAnchor,
  onResolveComment,
  onReplyComment,
  onDeleteAssistantThread,
  onSetCommentInternal,
}: CommentsSummaryProps) {
  const anchorLabel = useAnchorLabeler();
  const [drafts, setDrafts] = useState<Record<string, string>>({});
  const [sendingId, setSendingId] = useState<string | null>(null);
  const openVisibleCommentsCount = visibleComments.filter((c) => !c.resolved).length;
  const isCommentSubset =
    hasTextOrAuthorFilter ||
    scope === 'needs_attention' ||
    (scope === 'assistant' && visibleComments.length !== comments.length);
  return (
              <div data-testid="comments-section" className="pt-2 space-y-2">
                <div className="px-1 flex items-center justify-between gap-2">
                  <span className="text-meta font-medium text-heading flex items-center gap-1.5">
                    <MessageSquare className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>
                      {isCommentSubset
                        ? t`Komentarze (${visibleComments.length} z ${comments.length})`
                        : t`Komentarze (${countText(openVisibleCommentsCount || openCommentsCount, 'otwarty', 'otwarte', 'otwartych')})`}
                    </span>
                  </span>
                </div>
                {visibleComments.length === 0 ? (
                  <p className="text-meta text-muted px-1 py-1">
                    {hasTextOrAuthorFilter
                      ? t('Brak komentarzy pasujących do filtrów.')
                      : t('Brak otwartych komentarzy wymagających sprawdzenia.')}
                  </p>
                ) : (
                  <div className="space-y-2">
                    {visibleComments.map((comment) => (
                      <div
                        key={comment.id}
                        data-testid="inspector-comment-card"
                        data-comment-id={comment.id}
                        className="p-2.5 bg-card border border-rule rounded-ui text-label space-y-1.5"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <button
                            type="button"
                            onClick={() => onJumpToAnchor(comment.anchorId)}
                            className="text-left font-medium text-ink hover:underline truncate"
                          >
                            {authorLabel(comment.author)}
                          </button>
                          <span className="font-mono text-meta text-muted shrink-0" title={humanAnchorLabel(comment.anchorId, anchorLabel)} data-anchor-id={comment.anchorId}>
                            {humanAnchorLabel(comment.anchorId, anchorLabel)}
                          </span>
                        </div>
                        <p className={`text-muted leading-relaxed ${comment.resolved ? 'line-through' : ''}`}>
                          {comment.body}
                        </p>
                        <div className="flex items-center justify-between pt-0.5 text-meta">
                          <span className={comment.needsVerification ? 'text-check font-medium' : 'text-muted'}>
                            {comment.replies.length > 0
                              ? t`Odpowiedzi: ${comment.replies.length}`
                              : comment.needsVerification
                                ? t('Cytowanie: do sprawdzenia')
                                : comment.resolved ? t('Wątek rozwiązany') : t('Wątek otwarty')}
                          </span>
                          <button
                            type="button"
                            onClick={() => onResolveComment(comment.id, !comment.resolved)}
                            className="text-ink font-medium hover:underline"
                          >
                            {comment.resolved ? t('Wznów') : t('Rozwiąż')}
                          </button>
                        </div>
                        {comment.replies.length > 0 && (
                          <div className="space-y-1.5 border-t border-rule pt-1.5">
                            {comment.replies.map((reply) => (
                              <div key={reply.id} data-testid="comment-reply" className="space-y-0.5">
                                <p className="text-meta font-medium text-ink">{authorLabel(reply.author)}</p>
                                <p className="text-muted leading-relaxed">{reply.body}</p>
                              </div>
                            ))}
                          </div>
                        )}
                        {onReplyComment && (
                          <form
                            className="space-y-1.5 pt-0.5"
                            onSubmit={async (event) => {
                              event.preventDefault();
                              const body = (drafts[comment.id] ?? '').trim();
                              if (!body || sendingId) return;
                              setSendingId(comment.id);
                              try {
                                const ok = await onReplyComment(comment.id, body);
                                if (ok !== false) setDrafts((prev) => ({ ...prev, [comment.id]: '' }));
                              } finally {
                                setSendingId((current) => (current === comment.id ? null : current));
                              }
                            }}
                          >
                            <label htmlFor={`comment-reply-${comment.id}`} className="text-meta font-medium text-ink">{t('Odpowiedz')}</label>
                            <textarea
                              id={`comment-reply-${comment.id}`}
                              data-testid="comment-reply-input"
                              aria-label={t`Odpowiedz w wątku ${authorLabel(comment.author)}`}
                              placeholder={t('Napisz odpowiedź…')}
                              rows={2}
                              value={drafts[comment.id] ?? ''}
                              onChange={(event) => setDrafts((prev) => ({ ...prev, [comment.id]: event.target.value }))}
                              onKeyDown={(event) => {
                                if (event.key === 'Enter' && !event.shiftKey) {
                                  event.preventDefault();
                                  event.currentTarget.form?.requestSubmit();
                                }
                              }}
                              className="field w-full px-2 py-1.5 text-label resize-y min-h-10"
                            />
                            <div className="flex justify-end">
                              <button
                                type="submit"
                                data-testid="comment-reply-send"
                                disabled={!(drafts[comment.id] ?? '').trim() || sendingId === comment.id}
                                className="px-2.5 py-1 text-label font-medium action-primary disabled:opacity-50"
                              >{t('Wyślij')}</button>
                            </div>
                          </form>
                        )}
                        {comment.author === 'Asystent' ? (
                          <p data-testid="assistant-comment-internal-note" className="text-meta text-check">{t('Komentarz Asystenta — domyślnie wewnętrzny (nie trafi do wersji dla klienta, chyba że wybierzesz go przy eksporcie).')}</p>
                        ) : comment.internal ? (
                          <p className="text-meta text-check">{t('Komentarz wewnętrzny: nie trafi do wersji dla drugiej strony.')}</p>
                        ) : null}
                        {(onDeleteAssistantThread && comment.author === 'Asystent') || (onSetCommentInternal && ((lawyerAuthor && comment.author === lawyerAuthor) || Boolean(confirmedAuthorAliases?.includes(comment.author)))) ? (
                          <div className="flex items-center gap-3 text-meta">
                            {onDeleteAssistantThread && comment.author === 'Asystent' && (
                              <button type="button" onClick={() => onDeleteAssistantThread(comment)} className="text-danger font-medium hover:underline">{t('Usuń wątek')}</button>
                            )}
                            {onSetCommentInternal && ((lawyerAuthor && comment.author === lawyerAuthor) || Boolean(confirmedAuthorAliases?.includes(comment.author))) && (
                              <button type="button" onClick={() => onSetCommentInternal(comment.stableId ?? comment.id, !comment.internal)} className="text-ink font-medium hover:underline">
                                {comment.internal ? t('Zdejmij oznaczenie „wewnętrzny”') : t('Oznacz jako wewnętrzny')}
                              </button>
                            )}
                          </div>
                        ) : null}
                      </div>
                    ))}
                  </div>
                )}
              </div>
  );
}
