/**
 * Collapsible "Zadania dla Asystenta" section mounted at the top of ChangesTab.
 *
 * - Renders `null` when there are 0 tasks and the composer is closed (100% identical to pre-feature UI).
 * - Dictation-first composer: auto-focused multi-line <textarea rows={3}>, submits ONLY on ⌘Enter / Ctrl+Enter or
 *   button click (bare Enter inserts a newline so dictation pauses never submit prematurely).
 * - Designed to fit cleanly in 272 px narrow split-screen without horizontal overflow.
 * - Never uses Word-comment terminology ("komentarz", "wątek", "uwaga", "polecenia"); icon is strictly ListTodo.
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Check,
  ChevronDown,
  ChevronRight,
  Copy,
  ListTodo,
  MapPin,
  Pencil,
  RotateCcw,
  Send,
  Trash2,
} from 'lucide-react';
import type { LawyerInstructionView } from '../../core/types';
import {
  instructionCharCounter,
  LAWYER_TASK_LIMITS,
  LAWYER_TASK_PASTE_TRUNCATION_NOTICE,
  pasteExceedsInstructionLimit,
} from '../../core/lawyer-tasks';
import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import { t } from '../../i18n';

export interface TaskComposerTarget {
  stableIds: string[];
  quote: string;
  prefix?: string;
  suffix?: string;
  locationLabel?: string;
}

export interface LawyerTasksSectionProps {
  tasks: readonly LawyerInstructionView[];
  composerTarget: TaskComposerTarget | null;
  hasCurrentSelection: boolean;
  /** Number of active push targets (`--wait-for-tasks`/Claude hook waiters + bound T3 Code thread). */
  assistantListenerCount?: number;
  /** True when a local T3 Code thread is bound for idle-safe `t3 thread send` wakeups. */
  t3ThreadBound?: boolean;
  /** True while a Claude Code CLI Stop hook (`tropword --claude-stop-hook`) is armed on the Hub. */
  claudeHookConnected?: boolean;
  onUnbindT3Thread?: () => Promise<void>;
  /** When true and a push target is ready, submitting a new task immediately dispatches it to the Assistant. */
  autoSendTasks?: boolean;
  onToggleAutoSend?: (enabled: boolean) => void;
  onDispatchTasks?: () => Promise<boolean>;
  onCancelComposer: () => void;
  onCreateTask: (
    instruction: string,
    target: TaskComposerTarget,
    options?: { sendNow?: boolean },
  ) => Promise<boolean>;
  onUpdateTask: (id: string, patch: { instruction?: string; done?: boolean; expectedUpdatedAt?: string }) => Promise<boolean>;
  onRepinTask: (task: LawyerInstructionView) => Promise<boolean>;
  onDeleteTask: (task: LawyerInstructionView) => Promise<void>;
  onClearDone: () => Promise<void>;
  onCopyAllForAssistant: (tasks: readonly LawyerInstructionView[]) => void;
  onJumpToTask: (task: LawyerInstructionView) => void;
  onJumpToLinkedChange: (changeId: string) => void;
  onJumpToLinkedComment?: (commentId: string) => void;
  /** Unfinished task text per document: it outlives this section (tab change, closed panel, another document). */
  drafts?: Map<string, string>;
  docId?: string;
  /** Puts the caret back in the document (it was there before the task was edited). */
  onReturnToDocument?: () => void;
}

function statusPillProps(status: LawyerInstructionView['status']): { label: string; className: string } {
  if (status === 'proposed') {
    return { label: t('Zaproponowane'), className: 'bg-check-soft text-check border border-check-strong/60' };
  }
  if (status === 'done') {
    return { label: t('Zrobione'), className: 'bg-confirm-soft text-confirm border border-confirm-strong/60' };
  }
  return { label: t('Otwarte'), className: 'bg-task-soft text-task border border-task/25' };
}

export function LawyerTasksSection({
  tasks,
  composerTarget,
  hasCurrentSelection,
  assistantListenerCount = 0,
  t3ThreadBound = false,
  claudeHookConnected = false,
  onUnbindT3Thread,
  autoSendTasks = false,
  onToggleAutoSend,
  onDispatchTasks,
  onCancelComposer,
  onCreateTask,
  onUpdateTask,
  onRepinTask,
  onDeleteTask,
  onClearDone,
  onCopyAllForAssistant,
  onJumpToTask,
  onJumpToLinkedChange,
  onJumpToLinkedComment,
  drafts,
  docId = '',
  onReturnToDocument,
}: LawyerTasksSectionProps) {
  const anchorLabel = useAnchorLabeler();
  const [expanded, setExpanded] = useState(true);
  const [showProposed, setShowProposed] = useState(false);
  const [showDone, setShowDone] = useState(false);
  const [draft, setDraftState] = useState(() => drafts?.get(docId) ?? '');
  const setDraft = (value: string) => {
    setDraftState(value);
    if (value) drafts?.set(docId, value);
    else drafts?.delete(docId);
  };
  const [draftLimitNotice, setDraftLimitNotice] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [dispatching, setDispatching] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState('');
  const [editLimitNotice, setEditLimitNotice] = useState(false);
  const [busyId, setBusyId] = useState<string | null>(null);
  const composerRef = useRef<HTMLTextAreaElement>(null);
  const editRef = useRef<HTMLTextAreaElement>(null);
  const editFromDocument = useRef(false);

  // Auto-expand and focus textarea whenever the composer opens.
  // Text already typed stays when another passage is chosen: the task then concerns that passage.
  // Before the next key press (not in an animation frame): otherwise the first letter replaces the selected contract text.
  useLayoutEffect(() => {
    if (!composerTarget) return;
    setExpanded(true);
    const field = composerRef.current;
    field?.focus();
    field?.setSelectionRange(field.value.length, field.value.length);
  }, [composerTarget]);

  // The list was collapsed: the field exists only now.
  useLayoutEffect(() => {
    if (expanded) composerRef.current?.focus();
  }, [expanded]);

  useEffect(() => {
    if (!editingId) return;
    const frame = window.requestAnimationFrame(() => {
      const el = editRef.current;
      if (el) {
        el.focus();
        el.setSelectionRange(el.value.length, el.value.length);
      }
    });
    return () => window.cancelAnimationFrame(frame);
  }, [editingId]);

  const openTasks = tasks.filter((task) => task.status === 'open');
  const proposedTasks = tasks.filter((task) => task.status === 'proposed');
  const doneTasks = tasks.filter((task) => task.status === 'done');
  const hasListener = assistantListenerCount > 0 || t3ThreadBound || claudeHookConnected;
  const listenerLabel =
    t3ThreadBound && claudeHookConnected
      ? t('Połączono z T3 Code i Claude Code')
      : t3ThreadBound
        ? t('Połączono z T3 Code')
        : claudeHookConnected
          ? t('Połączono z Claude Code')
          : hasListener
            ? t('Asystent nasłuchuje')
            : t('Brak nasłuchu w czacie');

  const listenerBar = (
    <div
      data-testid="lawyer-tasks-listener-bar"
      className="px-2 py-1 rounded-ui bg-paper/70 border border-rule/80 flex flex-wrap items-center justify-between gap-x-2 gap-y-1 text-[11px] text-muted"
    >
      <span
        data-testid="lawyer-tasks-listener-status"
        data-listening={hasListener ? 'true' : 'false'}
        data-t3-bound={t3ThreadBound ? 'true' : 'false'}
        data-claude-hook={claudeHookConnected ? 'true' : 'false'}
        title={
          t3ThreadBound && claudeHookConnected
            ? t('Podpięto rozmowę T3 Code (t3 thread send) i hook Stop Claude Code (tropword --claude-stop-hook). Czat pozostaje wolny, a kliknięcie „Wyślij” automatycznie wybudzi Asystenta.')
            : t3ThreadBound
              ? t('Podpięto rozmowę T3 Code (t3 thread send). Czat pozostaje wolny bez przycisku Stop, a kliknięcie „Wyślij” automatycznie rozpocznie nową turę Asystenta.')
              : claudeHookConnected
                ? t('Podpięto hook Stop Claude Code (tropword --claude-stop-hook). Czat pozostaje wolny, a kliknięcie „Wyślij” automatycznie wybudzi Asystenta.')
                : hasListener
                  ? t('Asystent AI nasłuchuje na Twoje zadania (tropword --wait-for-tasks). Kliknij „Wyślij do Asystenta” lub naciśnij ⌘⇧↵.')
                  : t('Żaden czat nie jest podpięty. W T3 Code poproś o „podepnij rozmowę” (tropword --bind-t3), w Claude Code użyj hooka Stop (tropword --claude-stop-hook), w innym narzędziu „Kopiuj dla Asystenta” albo tropword --wait-for-tasks.')
        }
        className="inline-flex items-center gap-1.5 min-w-0"
      >
        <span
          className="w-2 h-2 rounded-full shrink-0"
          style={{ background: hasListener ? 'var(--s-ok)' : 'var(--border)' }}
          aria-hidden="true"
        />
        <span className={hasListener ? 'text-heading font-medium truncate' : 'truncate'}>
          {listenerLabel}
        </span>
      </span>
      <div className="inline-flex items-center gap-2 shrink-0">
        {hasListener && onToggleAutoSend && (
          <label className="inline-flex items-center gap-1.5 cursor-pointer select-none shrink-0">
            <input
              type="checkbox"
              data-testid="lawyer-tasks-autosend"
              checked={autoSendTasks}
              onChange={(e) => onToggleAutoSend(e.target.checked)}
              className="rounded border-edge"
            />
            <span>{t('Wysyłaj od razu')}</span>
          </label>
        )}
        {t3ThreadBound && onUnbindT3Thread && (
          <button
            type="button"
            data-testid="lawyer-tasks-unbind-t3"
            onClick={() => void onUnbindT3Thread()}
            title={t('Odłącz podpiętą rozmowę T3 Code')}
            className="text-[11px] text-muted hover:text-danger transition-colors shrink-0"
          >{t('Odłącz')}</button>
        )}
      </div>
    </div>
  );

  if (tasks.length === 0 && !composerTarget) {
    if (!t3ThreadBound && !claudeHookConnected) return null;
    return (
      <div data-testid="lawyer-tasks-t3-bar" data-tw-task-ui="true">
        {listenerBar}
      </div>
    );
  }

  const triggerDispatch = async () => {
    if (!onDispatchTasks || dispatching || openTasks.length === 0) return;
    setDispatching(true);
    try {
      await onDispatchTasks();
    } finally {
      setDispatching(false);
    }
  };

  const cancelComposer = () => {
    if (draft.trim().length > 80 && !window.confirm(t('Odrzucić wpisaną treść zadania dla Asystenta?'))) {
      return;
    }
    setDraft('');
    setDraftLimitNotice(false);
    onCancelComposer();
  };

  const closeEdit = () => {
    const card = editRef.current?.closest('[data-testid="task-card"]');
    if (editFromDocument.current) onReturnToDocument?.();
    else window.requestAnimationFrame(() => card?.querySelector<HTMLElement>('[data-testid="task-edit-btn"]')?.focus());
    setEditingId(null);
    setEditDraft('');
    setEditLimitNotice(false);
  };

  const submitComposer = async (sendNow = false) => {
    if (!composerTarget || submitting) return;
    const trimmed = draft.trim();
    if (!trimmed) return;
    setSubmitting(true);
    try {
      const ok = await onCreateTask(trimmed, composerTarget, sendNow ? { sendNow: true } : undefined);
      if (ok) {
        setDraft('');
        setDraftLimitNotice(false);
      }
    } finally {
      setSubmitting(false);
    }
  };

  const submitEdit = async (task: LawyerInstructionView) => {
    if (busyId) return;
    const trimmed = editDraft.trim();
    if (!trimmed) return;
    setBusyId(task.id);
    try {
      const ok = await onUpdateTask(task.id, { instruction: trimmed, expectedUpdatedAt: task.updatedAt });
      if (ok) closeEdit();
    } finally {
      setBusyId(null);
    }
  };

  const renderTaskCard = (task: LawyerInstructionView) => {
    const pill = statusPillProps(task.status);
    const isEditing = editingId === task.id;
    const isBusy = busyId === task.id;
    const placeLabel = task.anchorId
      ? humanLocationLabel(task.locationLabel, task.anchorId, anchorLabel)
      : task.locationLabel || t('Dokument');
    const linkedChangeId = task.linkedChangeIds?.[0];
    const linkedCommentId = task.linkedCommentIds?.[0];

    return (
      <div
        key={task.id}
        data-testid="task-card"
        data-task-id={task.id}
        data-task-status={task.status}
        data-tw-task-ui="true"
        className="p-2.5 rounded-ui border border-rule bg-paper space-y-1.5 text-label min-w-0"
      >
        <div className="flex items-center justify-between gap-1.5 min-w-0">
          <div className="flex items-center gap-1.5 min-w-0">
            <span
              data-testid="task-seq-badge"
              className="inline-flex items-center justify-center px-1.5 py-0.5 rounded-full font-mono text-[10px] font-semibold leading-none shrink-0"
              style={{ background: 'var(--tw-task)', color: 'var(--tw-on-task, #ffffff)' }}
            >
              #{task.seq}
            </span>
            <button
              type="button"
              data-testid="task-jump-btn"
              onClick={() => onJumpToTask(task)}
              title={t('Przejdź do miejsca w dokumencie')}
              className="text-meta font-medium text-heading hover:underline truncate text-left min-w-0"
            >
              {placeLabel}
            </button>
          </div>
          <span className={`px-1.5 py-0.5 rounded-full text-[10px] font-medium leading-none shrink-0 ${pill.className}`}>
            {pill.label}
          </span>
        </div>

        {task.anchorState === 'text_changed' && (
          <div
            data-testid="task-anchor-warning"
            className="px-2 py-1.5 rounded-ui bg-check-soft border border-check-strong/50 text-[11px] leading-4 text-check space-y-1"
          >
            <div className="flex items-start gap-1.5">
              <AlertTriangle className="w-3 h-3 shrink-0 mt-0.5" aria-hidden="true" />
              <span>{t('Treść tego fragmentu zmieniła się od czasu przypięcia.')}</span>
            </div>
            <button
              type="button"
              data-testid="task-repin-btn"
              disabled={!hasCurrentSelection || isBusy}
              title={t('Zaznacz aktualny fragment w dokumencie i kliknij, aby odświeżyć przypięcie')}
              onClick={() => {
                setBusyId(task.id);
                void onRepinTask(task).finally(() => setBusyId(null));
              }}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-ui bg-paper text-ink border border-check-strong/60 hover:bg-surface text-[11px] font-medium transition-colors"
            >
              <MapPin className="w-3 h-3 shrink-0" aria-hidden="true" />
              <span>{t('Przypnij do zaznaczenia')}</span>
            </button>
          </div>
        )}

        {task.anchorState === 'missing' && (
          <div
            data-testid="task-anchor-missing"
            className="px-2 py-1.5 rounded-ui bg-danger-soft border border-danger-strong/60 text-[11px] leading-4 text-danger space-y-1"
          >
            <div className="flex items-start gap-1.5">
              <AlertTriangle className="w-3 h-3 shrink-0 mt-0.5" aria-hidden="true" />
              <span>{t('Akapit zniknął z dokumentu.')}</span>
            </div>
            <button
              type="button"
              data-testid="task-repin-btn"
              disabled={!hasCurrentSelection || isBusy}
              onClick={() => {
                setBusyId(task.id);
                void onRepinTask(task).finally(() => setBusyId(null));
              }}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-ui bg-paper text-ink border border-danger-strong/60 hover:bg-surface text-[11px] font-medium transition-colors"
            >
              <MapPin className="w-3 h-3 shrink-0" aria-hidden="true" />
              <span>{t('Przypnij do zaznaczenia')}</span>
            </button>
          </div>
        )}

        {task.quote && (
          <p className="text-meta text-muted italic line-clamp-2 break-words border-l border-rule pl-2">
            „{task.quote}”
          </p>
        )}

        {isEditing ? (
          <div className="space-y-1.5">
            <textarea
              ref={editRef}
              rows={3}
              data-testid="task-edit-textarea"
              value={editDraft}
              maxLength={LAWYER_TASK_LIMITS.instruction}
              onChange={(e) => {
                const value = e.target.value;
                setEditDraft(value);
                if (value.length < LAWYER_TASK_LIMITS.instruction) setEditLimitNotice(false);
              }}
              onPaste={(e) => {
                const pasted = e.clipboardData.getData('text');
                const el = e.currentTarget;
                if (
                  pasteExceedsInstructionLimit(
                    editDraft,
                    el.selectionStart ?? editDraft.length,
                    el.selectionEnd ?? editDraft.length,
                    pasted,
                  )
                ) {
                  setEditLimitNotice(true);
                }
              }}
              onKeyDown={(e) => {
                if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                  e.preventDefault();
                  e.stopPropagation();
                  void submitEdit(task);
                } else if (e.key === 'Escape') {
                  e.preventDefault();
                  e.stopPropagation();
                  closeEdit();
                }
              }}
              className="w-full px-2 py-1.5 text-label text-ink bg-canvas border border-edge rounded-ui resize-y focus:outline-none focus:ring-1 focus:ring-focus"
            />
            {editLimitNotice && (
              <p
                data-testid="task-edit-limit-notice"
                role="status"
                className="text-[11px] leading-4 text-danger"
              >
                {LAWYER_TASK_PASTE_TRUNCATION_NOTICE}
              </p>
            )}
            <div className="flex items-center justify-between gap-1.5">
              <span
                data-testid="task-edit-counter"
                className={`text-[10px] ${
                  editDraft.length >= LAWYER_TASK_LIMITS.instruction ? 'text-danger font-medium' : 'text-muted'
                }`}
              >
                {instructionCharCounter(editDraft.length) ?? ''}
              </span>
              <div className="flex items-center justify-end gap-1.5">
                <button
                  type="button"
                  onClick={closeEdit}
                  className="px-2 py-1 text-[11px] font-medium action-secondary"
                >{t('Anuluj')}</button>
                <button
                  type="button"
                  data-testid="task-edit-save"
                  disabled={isBusy || !editDraft.trim()}
                  onClick={() => void submitEdit(task)}
                  className="px-2 py-1 text-[11px] font-medium action-primary"
                >{t('Zapisz (⌘↵)')}</button>
              </div>
            </div>
          </div>
        ) : (
          <p className="text-label text-ink whitespace-pre-wrap break-words leading-snug">
            {task.instruction}
          </p>
        )}

        {!isEditing && (
          <div className="pt-0.5 flex flex-wrap items-center gap-x-2 gap-y-1 text-[11px] text-muted">
            {linkedChangeId && (
              <button
                type="button"
                data-testid="task-see-change-btn"
                onClick={() => onJumpToLinkedChange(linkedChangeId)}
                className="inline-flex items-center gap-0.5 font-medium text-check hover:underline"
              >
                <span>{t('Zobacz zmianę')}</span>
                <ArrowRight className="w-3 h-3 shrink-0" aria-hidden="true" />
              </button>
            )}
            {linkedCommentId && onJumpToLinkedComment && (
              <button
                type="button"
                data-testid="task-see-comment-btn"
                onClick={() => onJumpToLinkedComment(linkedCommentId)}
                className="inline-flex items-center gap-0.5 font-medium text-check hover:underline"
              >
                <span>{t('Zobacz komentarz')}</span>
                <ArrowRight className="w-3 h-3 shrink-0" aria-hidden="true" />
              </button>
            )}
            <button
              type="button"
              data-testid="task-edit-btn"
              disabled={isBusy}
              onMouseDown={() => {
                editFromDocument.current = Boolean(document.activeElement?.closest('.ProseMirror'));
              }}
              onClick={(e) => {
                if (e.detail === 0) editFromDocument.current = false; // pressed with the keyboard
                setEditingId(task.id);
                setEditDraft(task.instruction);
                setEditLimitNotice(false);
              }}
              className="inline-flex items-center gap-0.5 hover:text-ink transition-colors"
            >
              <Pencil className="w-3 h-3 shrink-0" aria-hidden="true" />
              <span>{t('Edytuj')}</span>
            </button>
            <button
              type="button"
              data-testid="task-toggle-done-btn"
              disabled={isBusy}
              onClick={() => {
                setBusyId(task.id);
                void onUpdateTask(task.id, { done: task.status !== 'done', expectedUpdatedAt: task.updatedAt }).finally(
                  () => setBusyId(null),
                );
              }}
              className="inline-flex items-center gap-0.5 hover:text-ink transition-colors"
            >
              {task.status === 'done' ? (
                <>
                  <RotateCcw className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>{t('Wznów')}</span>
                </>
              ) : (
                <>
                  <Check className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span>{t('Zrobione')}</span>
                </>
              )}
            </button>
            <button
              type="button"
              data-testid="task-delete-btn"
              disabled={isBusy}
              onClick={() => {
                setBusyId(task.id);
                void onDeleteTask(task).finally(() => setBusyId(null));
              }}
              className="inline-flex items-center gap-0.5 hover:text-danger transition-colors ml-auto"
            >
              <Trash2 className="w-3 h-3 shrink-0" aria-hidden="true" />
              <span>{t('Usuń')}</span>
            </button>
          </div>
        )}
      </div>
    );
  };

  return (
    <section
      aria-label={t('Zadania dla Asystenta')}
      data-testid="lawyer-tasks-section"
      data-tw-task-ui="true"
      className="rounded-ui border border-rule bg-surface/75 overflow-hidden"
    >
      <div className="px-2.5 py-2 flex flex-wrap items-center justify-between gap-1.5 border-b border-rule/70">
        <button
          type="button"
          data-testid="lawyer-tasks-toggle"
          aria-expanded={expanded}
          onClick={() => setExpanded((open) => !open)}
          className="inline-flex items-center gap-1.5 min-w-0 text-left text-meta font-semibold text-heading"
        >
          {expanded ? (
            <ChevronDown className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
          ) : (
            <ChevronRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
          )}
          <ListTodo className="w-3.5 h-3.5 shrink-0" style={{ color: 'var(--tw-task)' }} aria-hidden="true" />
          <span className="truncate">{t('Zadania dla Asystenta')}</span>
          {openTasks.length > 0 && (
            <span
              data-testid="lawyer-tasks-count"
              className="px-1.5 py-0.5 rounded-full font-mono text-[10px] font-semibold leading-none shrink-0"
              style={{ background: 'var(--tw-task-bg)', color: 'var(--tw-task)' }}
            >
              {openTasks.length}
            </span>
          )}
        </button>

        {openTasks.length > 0 && (
          <div className="flex flex-wrap items-center gap-1.5 shrink-0">
            {onDispatchTasks && hasListener && (
              <button
                type="button"
                data-testid="lawyer-tasks-dispatch"
                disabled={dispatching}
                onClick={() => void triggerDispatch()}
                title={t('Wyślij otwarte zadania do nasłuchującego Asystenta (⌘⇧↵)')}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-ui text-[11px] font-medium action-primary transition-colors shrink-0"
              >
                <Send className="w-3 h-3 shrink-0" aria-hidden="true" />
                <span>{dispatching ? t('Wysyłanie…') : t`Wyślij do Asystenta (${openTasks.length})`}</span>
              </button>
            )}
            <button
              type="button"
              data-testid="lawyer-tasks-copy-all"
              onClick={() => onCopyAllForAssistant(openTasks)}
              title={t('Skopiuj listę otwartych zadań w Markdown do wklejenia w czacie Asystenta')}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-ui text-[11px] font-medium action-secondary transition-colors shrink-0"
            >
              <Copy className="w-3 h-3 shrink-0" aria-hidden="true" />
              <span>{hasListener ? t`Kopiuj (${openTasks.length})` : t`Kopiuj dla Asystenta (${openTasks.length})`}</span>
            </button>
          </div>
        )}
      </div>

      {expanded && (
        <div className="p-2 space-y-2">
          {(hasListener || openTasks.length > 0) && listenerBar}
          {composerTarget && (
            <div
              data-testid="task-composer"
              data-tw-task-ui="true"
              className="p-2.5 rounded-ui border border-task/40 bg-paper space-y-2"
            >
              <div className="flex items-center justify-between gap-1.5 min-w-0">
                <span
                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-ui text-[11px] font-medium truncate"
                  style={{ background: 'var(--tw-task-bg)', color: 'var(--tw-task)' }}
                >
                  <ListTodo className="w-3 h-3 shrink-0" aria-hidden="true" />
                  <span className="truncate">{composerTarget.locationLabel || t('Zaznaczony fragment')}</span>
                </span>
                {composerTarget.stableIds.length > 1 && (
                  <span className="text-[10px] text-muted shrink-0">
                    {composerTarget.stableIds.length}{' '}{t('akap.')}</span>
                )}
              </div>

              {composerTarget.quote && (
                <p className="text-meta text-muted italic truncate border-l border-rule pl-2">
                  „{composerTarget.quote}”
                </p>
              )}

              <textarea
                ref={composerRef}
                rows={3}
                data-testid="task-composer-textarea"
                data-tw-task-ui="true"
                value={draft}
                maxLength={LAWYER_TASK_LIMITS.instruction}
                onChange={(e) => {
                  const value = e.target.value;
                  setDraft(value);
                  if (value.length < LAWYER_TASK_LIMITS.instruction) setDraftLimitNotice(false);
                }}
                onPaste={(e) => {
                  const pasted = e.clipboardData.getData('text');
                  const el = e.currentTarget;
                  if (
                    pasteExceedsInstructionLimit(
                      draft,
                      el.selectionStart ?? draft.length,
                      el.selectionEnd ?? draft.length,
                      pasted,
                    )
                  ) {
                    setDraftLimitNotice(true);
                  }
                }}
                onKeyDown={(e) => {
                  if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                    e.preventDefault();
                    e.stopPropagation();
                    void submitComposer(e.shiftKey && hasListener);
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    e.stopPropagation();
                    cancelComposer();
                  }
                }}
                placeholder={t('Co ma zrobić Asystent? (możesz też podyktować)')}
                aria-label={t('Treść zadania dla Asystenta')}
                className="w-full px-2 py-1.5 text-label text-ink bg-canvas border border-edge rounded-ui resize-y placeholder:text-muted focus:outline-none focus:ring-1 focus:ring-focus"
              />

              {draftLimitNotice && (
                <p
                  data-testid="task-composer-limit-notice"
                  role="status"
                  className="text-[11px] leading-4 text-danger"
                >
                  {LAWYER_TASK_PASTE_TRUNCATION_NOTICE}
                </p>
              )}

              <div className="flex flex-wrap items-center justify-between gap-1.5">
                <span
                  data-testid="task-composer-counter"
                  className={`text-[10px] ${
                    draft.length >= LAWYER_TASK_LIMITS.instruction ? 'text-danger font-medium' : 'text-muted'
                  }`}
                >
                  {instructionCharCounter(draft.length) ??
                    (hasListener && !autoSendTasks
                      ? t('Enter = nowa linia · ⌘↵ = dodaj · ⌘⇧↵ = wyślij')
                      : hasListener && autoSendTasks
                        ? t('Enter = nowa linia · ⌘↵ = wyślij')
                        : t('Enter = nowa linia · ⌘↵ = dodaj'))}
                </span>
                <div className="flex flex-wrap items-center justify-end gap-1.5">
                  <button
                    type="button"
                    data-testid="task-composer-cancel"
                    onClick={cancelComposer}
                    className="px-2 py-1 text-[11px] font-medium action-secondary transition-colors"
                  >{t('Anuluj')}</button>
                  <button
                    type="button"
                    data-testid="task-composer-submit"
                    disabled={submitting || !draft.trim()}
                    onClick={() => void submitComposer(false)}
                    className={`px-2.5 py-1 text-[11px] font-medium transition-colors ${
                      hasListener && !autoSendTasks ? 'action-secondary' : 'action-primary'
                    }`}
                  >
                    {submitting
                      ? autoSendTasks && hasListener
                        ? t('Wysyłanie…')
                        : t('Dodawanie…')
                      : autoSendTasks && hasListener
                        ? t('Wyślij (⌘↵)')
                        : t('Dodaj (⌘↵)')}
                  </button>
                  {hasListener && !autoSendTasks && (
                    <button
                      type="button"
                      data-testid="task-composer-submit-and-send"
                      disabled={submitting || !draft.trim()}
                      onClick={() => void submitComposer(true)}
                      title={t('Dodaj zadanie i wyślij je od razu do nasłuchującego Asystenta (⌘⇧↵)')}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium action-primary transition-colors"
                    >
                      <Send className="w-3 h-3 shrink-0" aria-hidden="true" />
                      <span>{submitting ? t('Wysyłanie…') : t('Wyślij (⌘⇧↵)')}</span>
                    </button>
                  )}
                </div>
              </div>

              <p className="text-[11px] leading-4 text-muted">{t('Prywatne — tylko w sesji, nigdy nie trafi do pliku .docx.')}</p>
            </div>
          )}

          {openTasks.length > 0 && (
            <div className="space-y-1.5">{openTasks.map(renderTaskCard)}</div>
          )}

          {proposedTasks.length > 0 && (
            <div
              data-testid="lawyer-tasks-proposed-group"
              className={openTasks.length > 0 ? 'pt-1 border-t border-rule/70 space-y-1.5' : 'space-y-1.5'}
            >
              <button
                type="button"
                data-testid="lawyer-tasks-proposed-toggle"
                aria-expanded={showProposed}
                onClick={() => setShowProposed((open) => !open)}
                className="inline-flex items-center gap-1 text-[11px] font-medium text-check hover:underline transition-colors"
              >
                {showProposed ? (
                  <ChevronDown className="w-3 h-3 shrink-0" aria-hidden="true" />
                ) : (
                  <ChevronRight className="w-3 h-3 shrink-0" aria-hidden="true" />
                )}
                <span>{t('Zaproponowane (')}{proposedTasks.length})</span>
              </button>
              {showProposed && (
                <div className="space-y-1.5">{proposedTasks.map(renderTaskCard)}</div>
              )}
            </div>
          )}

          {doneTasks.length > 0 && (
            <div data-testid="lawyer-tasks-done-group" className="pt-1 border-t border-rule/70 space-y-1.5">
              <div className="flex items-center justify-between gap-2">
                <button
                  type="button"
                  data-testid="lawyer-tasks-done-toggle"
                  aria-expanded={showDone}
                  onClick={() => setShowDone((open) => !open)}
                  className="inline-flex items-center gap-1 text-[11px] font-medium text-muted hover:text-ink transition-colors"
                >
                  {showDone ? (
                    <ChevronDown className="w-3 h-3 shrink-0" aria-hidden="true" />
                  ) : (
                    <ChevronRight className="w-3 h-3 shrink-0" aria-hidden="true" />
                  )}
                  <span>{t('Zrobione (')}{doneTasks.length})</span>
                </button>
                <button
                  type="button"
                  data-testid="lawyer-tasks-clear-done"
                  onClick={() => void onClearDone()}
                  className="text-[11px] text-muted hover:text-danger transition-colors"
                >{t('Usuń zrobione')}</button>
              </div>
              {showDone && <div className="space-y-1.5 opacity-85">{doneTasks.map(renderTaskCard)}</div>}
            </div>
          )}
        </div>
      )}
    </section>
  );
}
