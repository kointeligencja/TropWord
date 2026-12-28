import { useSyncExternalStore } from 'react';
import { AlertCircle, CheckCircle2, X } from 'lucide-react';
import { dismissNotice, getNoticeSnapshot, subscribeNotice } from '../app/notice-store';
import { t, tm } from '../i18n';

interface NoticeHostProps {
  /** `banner`: high-contrast top banner for error notices. `toast`: floating bottom-center info toast, fixed to the window and above open dialogs (render it outside the isolated workbench). */
  variant: 'banner' | 'toast';
  /** Banner only: hide an error that duplicates the external-change banner. */
  suppressExternalChangeDuplicate?: boolean;
  /**
   * Banner only (QA P1-4): messages another red banner already shows (the editor window's conflict strip, the
   * external-change banner, the hub-restart banner); an error notice with the same text is not shown a second time.
   */
  suppressMessages?: readonly string[];
}

/** QA P1-4: the error notice repeats a message already shown by another red banner (compared without outer spaces). */
export function isDuplicateNotice(message: string, shown: readonly string[] = []): boolean {
  const text = message.trim();
  return text.length > 0 && shown.some((other) => other.trim() === text);
}

export function NoticeHost({ variant, suppressExternalChangeDuplicate = false, suppressMessages = [] }: NoticeHostProps) {
  const notice = useSyncExternalStore(subscribeNotice, getNoticeSnapshot, getNoticeSnapshot);
  if (!notice) return null;

  if (variant === 'banner') {
    if (notice.kind !== 'error') return null;
    if (suppressExternalChangeDuplicate && /zmienił się na dysku poza TropWord|usunięty z dysku/i.test(notice.message)) {
      return null;
    }
    if (isDuplicateNotice(notice.message, suppressMessages)) return null;
    return (
      <div
        role="status"
        className="shrink-0 px-4 lg:px-6 py-2 text-label flex items-start justify-between gap-3 border-b bg-danger-soft text-danger border-danger-strong"
      >
        <div className="flex items-start gap-2 min-w-0">
          <AlertCircle className="w-3.5 h-3.5 shrink-0 mt-0.5 text-danger" aria-hidden="true" />
          <span className="leading-snug break-words">{tm(notice.message)}</span>
        </div>
        <button
          type="button"
          onClick={dismissNotice}
          aria-label={t('Zamknij komunikat')}
          className="p-1 rounded-ui hover:bg-danger-strong/50 shrink-0 transition-colors"
        >
          <X className="w-3.5 h-3.5" aria-hidden="true" />
        </button>
      </div>
    );
  }

  if (notice.kind !== 'info') return null;
  return (
    <div
      role="status"
      data-testid="info-toast"
      className="fixed bottom-3 left-3 z-[60] max-w-[min(380px,calc(100%-2rem))] bg-tooltip text-on-tooltip border border-white/10 rounded-ui shadow-dialog px-3.5 py-2 text-label flex items-start gap-2.5"
    >
      <CheckCircle2 className="w-3.5 h-3.5 shrink-0 mt-0.5 text-confirm-dot" aria-hidden="true" />
      <span className="leading-snug break-words min-w-0">{tm(notice.message)}</span>
      {notice.action && (
        <button
          type="button"
          data-testid="info-toast-action"
          onClick={() => {
            const fn = notice.action?.onClick;
            dismissNotice();
            fn?.();
          }}
          className="px-2 py-0.5 rounded-ui bg-white/15 hover:bg-white/25 text-on-tooltip text-meta font-medium shrink-0 transition-colors"
        >
          {tm(notice.action.label)}
        </button>
      )}
      <button
        type="button"
        onClick={dismissNotice}
        aria-label={t('Zamknij komunikat')}
        className="p-0.5 rounded-full opacity-75 hover:opacity-100 shrink-0 transition-opacity"
      >
        <X className="w-3.5 h-3.5" aria-hidden="true" />
      </button>
    </div>
  );
}
