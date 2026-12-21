/**
 * Hub-side store for "Zadania dla Asystenta" (1A live selection in RAM + 1B private task queue persisted ONLY in
 * X.asystent.session.json). Kept completely separate from .docx / .pdf / export / compare code paths.
 */
import crypto from 'node:crypto';
import type {
  ActiveSelection,
  ActiveSelectionView,
  DocumentSnapshot,
  LawyerInstruction,
  LawyerInstructionView,
  SnapshotAnchor,
  TaskDispatchEvent,
} from '../core/types';
import {
  LAWYER_TASK_LIMITS,
  normalizeTaskText,
  parsePersistedInstructions,
  reconcileLawyerInstructions,
  sanitizeActiveSelection,
  sanitizePersistedInstruction,
  sanitizeTaskAnchor,
  validateInstructionText,
  viewActiveSelection,
} from '../core/lawyer-tasks';
import type { ParagraphIdLedger } from '../core/stable-para-ids';

export class LawyerTaskValidationError extends Error {
  readonly code = 'invalid_task' as const;
  constructor(message: string) {
    super(message);
    this.name = 'LawyerTaskValidationError';
  }
}

export class LawyerTaskNotFoundError extends Error {
  readonly code = 'task_not_found' as const;
  constructor(id: string) {
    super(`Nie znaleziono zadania dla Asystenta o identyfikatorze „${id}”.`);
    this.name = 'LawyerTaskNotFoundError';
  }
}

export class LawyerTaskConflictError extends Error {
  readonly code = 'task_conflict' as const;
  readonly currentUpdatedAt: string;
  constructor(id: string, currentUpdatedAt: string) {
    super(`Zadanie „${id}” zostało w międzyczasie zmienione w innej karcie lub przez Asystenta. Odśwież listę i spróbuj ponownie.`);
    this.name = 'LawyerTaskConflictError';
    this.currentUpdatedAt = currentUpdatedAt;
  }
}

interface DocTaskState {
  items: LawyerInstruction[];
  seq: number;
}

/** Long-poll client kind: legacy `--wait-for-tasks` watchers vs idle-safe Claude Code Stop hooks. */
export type DispatchWaitClient = 'wait' | 'claude-code';

type ReconcileSnapshot = Pick<DocumentSnapshot, 'anchors' | 'trackedChanges' | 'comments' | 'docRevision'>;
type ReconcileLedger = Pick<ParagraphIdLedger, 'removed'> | undefined;

function hashAnchorText(anchors: readonly SnapshotAnchor[], stableIds: readonly string[], quote: string): string {
  const texts = stableIds
    .map((id) => anchors.find((anchor) => anchor.stableId === id)?.visibleText)
    .filter((text): text is string => typeof text === 'string');
  const source = texts.length > 0 ? texts.map(normalizeTaskText).join('\n') : normalizeTaskText(quote);
  return crypto.createHash('sha256').update(source, 'utf8').digest('hex').slice(0, 12);
}

function resolveLocationLabel(anchors: readonly SnapshotAnchor[], stableIds: readonly string[]): string {
  for (const id of stableIds) {
    const found = anchors.find((anchor) => anchor.stableId === id);
    if (found?.locationLabel) return found.locationLabel;
  }
  return 'Dokument';
}

function generateTaskId(existing: readonly LawyerInstruction[]): string {
  const taken = new Set(existing.map((item) => item.id));
  for (let i = 0; i < 16; i += 1) {
    const id = `li_${crypto.randomBytes(4).toString('hex')}`;
    if (!taken.has(id)) return id;
  }
  return `li_${crypto.randomBytes(6).toString('hex')}`;
}

export class LawyerTasksStore {
  /** 1A: docId -> (windowId -> ActiveSelection). Hub RAM only, never persisted. */
  private readonly selections = new Map<string, Map<string, ActiveSelection>>();
  /** 1B: docId -> { items, seq }. Persisted ONLY in X.asystent.session.json. */
  private readonly tasks = new Map<string, DocTaskState>();
  /** In-memory undo buffer for recently deleted tasks (capped per doc, never persisted). */
  private readonly recentlyRemoved = new Map<string, Map<string, { item: LawyerInstruction; index: number }>>();
  /** RAM-only live dispatch queue for `tropword --wait-for-tasks` (never persisted to disk). */
  private dispatchSeq = 0;
  private readonly recentDispatches: Array<{ event: TaskDispatchEvent; atMs: number }> = [];
  private readonly waiters = new Set<{
    watcherId?: string;
    docId?: string;
    client: DispatchWaitClient;
    resolve: (event: TaskDispatchEvent | null) => void;
    cleanup: () => void;
  }>();
  /** Brief reconnect grace window (3 s) for a watcher whose long-poll chunk just timed out so the green dot never flickers. */
  private readonly warmWatchers = new Map<string, { docId?: string; timer: ReturnType<typeof setTimeout> }>();
  private lastReportedListenerCount = 0;
  private lastReportedClaudeHookCount = 0;

  // ------------------------------------------------------------------------------------------------------------------
  // 1A: Live selection (RAM only)
  // ------------------------------------------------------------------------------------------------------------------

  setSelection(docId: string, windowId: string, rawSelection: unknown, now = new Date()): void {
    if (!docId || !windowId) return;
    if (rawSelection === null || rawSelection === undefined) {
      this.clearWindowDocSelection(docId, windowId);
      return;
    }
    const clean = sanitizeActiveSelection(rawSelection, now);
    if (!clean) {
      this.clearWindowDocSelection(docId, windowId);
      return;
    }
    let byWindow = this.selections.get(docId);
    if (!byWindow) {
      byWindow = new Map<string, ActiveSelection>();
      this.selections.set(docId, byWindow);
    }
    byWindow.set(windowId, clean);
  }

  private clearWindowDocSelection(docId: string, windowId: string): void {
    const byWindow = this.selections.get(docId);
    if (!byWindow) return;
    byWindow.delete(windowId);
    if (byWindow.size === 0) this.selections.delete(docId);
  }

  clearWindow(windowId: string): void {
    if (!windowId) return;
    for (const [docId, byWindow] of this.selections) {
      byWindow.delete(windowId);
      if (byWindow.size === 0) this.selections.delete(docId);
    }
  }

  clearDocSelections(docId: string): void {
    this.selections.delete(docId);
  }

  getActiveSelection(docId: string, anchors: readonly SnapshotAnchor[], now = Date.now()): ActiveSelectionView | undefined {
    const byWindow = this.selections.get(docId);
    if (!byWindow || byWindow.size === 0) return undefined;
    let best: ActiveSelection | undefined;
    let bestTs = -1;
    for (const [windowId, selection] of byWindow) {
      const ts = Date.parse(selection.capturedAt);
      const ageMs = Number.isFinite(ts) ? Math.max(0, now - ts) : 0;
      if (ageMs > LAWYER_TASK_LIMITS.selectionTtlMs) {
        byWindow.delete(windowId);
        continue;
      }
      const effectiveTs = Number.isFinite(ts) ? ts : 0;
      if (
        !best ||
        effectiveTs > bestTs ||
        (effectiveTs === bestTs && selection.kind === 'range' && best.kind !== 'range')
      ) {
        best = selection;
        bestTs = effectiveTs;
      }
    }
    if (byWindow.size === 0) this.selections.delete(docId);
    if (!best) return undefined;
    return viewActiveSelection(best, anchors, now);
  }

  // ------------------------------------------------------------------------------------------------------------------
  // 1B: Persisted task queue (sidecar only)
  // ------------------------------------------------------------------------------------------------------------------

  loadFromSidecar(docId: string, rawList: unknown, rawSeq: unknown): void {
    const parsed = parsePersistedInstructions(rawList, rawSeq);
    if (parsed.items.length > 0 || parsed.seq > 0) {
      this.tasks.set(docId, parsed);
    } else {
      this.tasks.delete(docId);
    }
  }

  /**
   * Keeps tasks across "Przeładuj z dysku" and "Przywróć oryginał", pruning links to changes/comments that no longer
   * exist in the reloaded document so tasks revert to `open` (unless explicitly marked `doneAt`).
   */
  preserveAcrossReload(
    docId: string,
    snapshot: Pick<DocumentSnapshot, 'trackedChanges' | 'comments'>,
    options: { fallbackRawList?: unknown; fallbackRawSeq?: unknown; reset?: boolean } = {},
  ): void {
    let state = this.tasks.get(docId);
    if (!state && (options.fallbackRawList !== undefined || options.fallbackRawSeq !== undefined)) {
      const parsed = parsePersistedInstructions(options.fallbackRawList, options.fallbackRawSeq);
      if (parsed.items.length > 0 || parsed.seq > 0) {
        state = parsed;
        this.tasks.set(docId, state);
      }
    }
    if (!state || state.items.length === 0) return;

    const validChangeIds = new Set(snapshot.trackedChanges.map((change) => change.changeId));
    const validCommentIds = new Set<string>();
    for (const comment of snapshot.comments) {
      validCommentIds.add(comment.id);
      if (comment.stableId) validCommentIds.add(comment.stableId);
    }

    for (const item of state.items) {
      if (!item.links || item.links.length === 0) continue;
      const kept = item.links.filter((link) => {
        if (link.kind === 'change') {
          if (options.reset) return validChangeIds.has(link.id);
          if (link.outcome === 'accepted') return true;
          return validChangeIds.has(link.id);
        }
        return validCommentIds.has(link.id);
      });
      if (kept.length > 0) item.links = kept;
      else delete item.links;
    }
  }

  hasTasks(docId: string): boolean {
    return (this.tasks.get(docId)?.items.length ?? 0) > 0;
  }

  hasCommentLinks(docId: string): boolean {
    const items = this.tasks.get(docId)?.items;
    if (!items || items.length === 0) return false;
    return items.some((item) => item.links?.some((link) => link.kind === 'comment'));
  }

  referencedCommentIds(docId: string): Set<string> {
    const out = new Set<string>();
    const items = this.tasks.get(docId)?.items;
    if (!items) return out;
    for (const item of items) {
      for (const link of item.links ?? []) {
        if (link.kind === 'comment') out.add(link.id);
      }
    }
    return out;
  }

  serializeForSidecar(docId: string): { lawyerInstructions?: LawyerInstruction[]; lawyerInstructionSeq?: number } {
    const state = this.tasks.get(docId);
    if (!state || state.items.length === 0) return {};
    return {
      lawyerInstructions: state.items.map((item) => ({
        ...item,
        anchor: { ...item.anchor, stableIds: [...item.anchor.stableIds] },
        ...(item.links ? { links: item.links.map((link) => ({ ...link })) } : {}),
      })),
      lawyerInstructionSeq: state.seq,
    };
  }

  reconcile(docId: string, snapshot: Pick<DocumentSnapshot, 'anchors' | 'trackedChanges' | 'comments'>, ledger: ReconcileLedger): LawyerInstructionView[] {
    const state = this.tasks.get(docId);
    if (!state || state.items.length === 0) return [];
    return reconcileLawyerInstructions(state.items, snapshot, ledger);
  }

  create(
    docId: string,
    rawInput: { instruction?: unknown; anchor?: unknown },
    snapshot: ReconcileSnapshot,
    ledger: ReconcileLedger,
    now = new Date(),
  ): { created: LawyerInstruction; views: LawyerInstructionView[] } {
    const text = validateInstructionText(rawInput.instruction);
    if (!text.ok) throw new LawyerTaskValidationError(text.reason);

    const anchor = sanitizeTaskAnchor(rawInput.anchor);
    if (!anchor) {
      throw new LawyerTaskValidationError('Zaznacz fragment lub akapit treści dokumentu, do którego chcesz przypiąć zadanie dla Asystenta.');
    }

    const state = this.tasks.get(docId) ?? { items: [], seq: 0 };
    if (state.items.length >= LAWYER_TASK_LIMITS.maxTasks) {
      throw new LawyerTaskValidationError(
        `Osiągnięto limit zadań dla Asystenta dla tego dokumentu (${LAWYER_TASK_LIMITS.maxTasks}). Usuń zrobione zadania, aby dodać nowe.`,
      );
    }

    const iso = now.toISOString();
    const seq = state.seq + 1;
    const created: LawyerInstruction = {
      id: generateTaskId(state.items),
      seq,
      instruction: text.text,
      anchor: {
        stableIds: anchor.stableIds,
        quote: anchor.quote,
        ...(anchor.prefix ? { prefix: anchor.prefix } : {}),
        ...(anchor.suffix ? { suffix: anchor.suffix } : {}),
        textHash: hashAnchorText(snapshot.anchors, anchor.stableIds, anchor.quote),
      },
      locationLabelAtPin: resolveLocationLabel(snapshot.anchors, anchor.stableIds),
      docRevisionAtPin: snapshot.docRevision,
      createdAt: iso,
      updatedAt: iso,
    };

    state.seq = seq;
    state.items.push(created);
    this.tasks.set(docId, state);

    return {
      created,
      views: reconcileLawyerInstructions(state.items, snapshot, ledger),
    };
  }

  update(
    docId: string,
    id: string,
    patch: { instruction?: unknown; done?: unknown; anchor?: unknown; expectedUpdatedAt?: unknown },
    snapshot: ReconcileSnapshot,
    ledger: ReconcileLedger,
    now = new Date(),
  ): { updated: LawyerInstruction; views: LawyerInstructionView[] } {
    const state = this.tasks.get(docId);
    const task = state?.items.find((item) => item.id === id);
    if (!state || !task) throw new LawyerTaskNotFoundError(id);

    if (typeof patch.expectedUpdatedAt === 'string' && patch.expectedUpdatedAt !== task.updatedAt) {
      throw new LawyerTaskConflictError(id, task.updatedAt);
    }

    let nextInstruction = task.instruction;
    if (patch.instruction !== undefined) {
      const text = validateInstructionText(patch.instruction);
      if (!text.ok) throw new LawyerTaskValidationError(text.reason);
      nextInstruction = text.text;
    }

    let nextAnchor = task.anchor;
    let nextLocationLabel = task.locationLabelAtPin;
    let nextDocRevisionAtPin = task.docRevisionAtPin;
    if (patch.anchor !== undefined) {
      const anchor = sanitizeTaskAnchor(patch.anchor);
      if (!anchor) {
        throw new LawyerTaskValidationError('Wskaż poprawny fragment lub akapit dokumentu, aby przypiąć zadanie.');
      }
      nextAnchor = {
        stableIds: anchor.stableIds,
        quote: anchor.quote,
        ...(anchor.prefix ? { prefix: anchor.prefix } : {}),
        ...(anchor.suffix ? { suffix: anchor.suffix } : {}),
        textHash: hashAnchorText(snapshot.anchors, anchor.stableIds, anchor.quote),
      };
      nextLocationLabel = resolveLocationLabel(snapshot.anchors, anchor.stableIds);
      nextDocRevisionAtPin = snapshot.docRevision;
    }

    if (patch.done !== undefined && typeof patch.done !== 'boolean') {
      throw new LawyerTaskValidationError('Pole done musi być wartością logiczną (true lub false).');
    }

    const iso = now.toISOString();
    task.instruction = nextInstruction;
    task.anchor = nextAnchor;
    task.locationLabelAtPin = nextLocationLabel;
    task.docRevisionAtPin = nextDocRevisionAtPin;
    if (patch.done === true) {
      task.doneAt = iso;
    } else if (patch.done === false) {
      delete task.doneAt;
      // Reopening a task that was auto-completed by an accepted change or resolved comment thread clears those completed links
      // so the derived status returns to `open` (or `proposed` if another open proposal/thread remains).
      if (task.links && task.links.length > 0) {
        const resolvedCommentIds = new Set<string>();
        for (const comment of snapshot.comments) {
          if (comment.resolved !== true) continue;
          resolvedCommentIds.add(comment.id);
          if (comment.stableId) resolvedCommentIds.add(comment.stableId);
        }
        const remaining = task.links.filter((link) => {
          if (link.kind === 'change' && link.outcome === 'accepted') return false;
          if (link.kind === 'comment' && resolvedCommentIds.has(link.id)) return false;
          return true;
        });
        if (remaining.length > 0) task.links = remaining;
        else delete task.links;
      }
    }
    task.updatedAt = iso;

    return {
      updated: task,
      views: reconcileLawyerInstructions(state.items, snapshot, ledger),
    };
  }

  remove(
    docId: string,
    id: string,
    snapshot: Pick<DocumentSnapshot, 'anchors' | 'trackedChanges' | 'comments'>,
    ledger: ReconcileLedger,
  ): { removed: LawyerInstruction; views: LawyerInstructionView[] } {
    const state = this.tasks.get(docId);
    if (!state) throw new LawyerTaskNotFoundError(id);
    const idx = state.items.findIndex((item) => item.id === id);
    if (idx < 0) throw new LawyerTaskNotFoundError(id);
    const [removed] = state.items.splice(idx, 1);
    const snapshotCopy: LawyerInstruction = {
      ...removed!,
      anchor: { ...removed!.anchor, stableIds: [...removed!.anchor.stableIds] },
      ...(removed!.links ? { links: removed!.links.map((link) => ({ ...link })) } : {}),
    };
    let bucket = this.recentlyRemoved.get(docId);
    if (!bucket) {
      bucket = new Map();
      this.recentlyRemoved.set(docId, bucket);
    }
    bucket.delete(removed!.id);
    bucket.set(removed!.id, { item: snapshotCopy, index: idx });
    while (bucket.size > 20) {
      const oldest = bucket.keys().next().value;
      if (oldest === undefined) break;
      bucket.delete(oldest);
    }
    return {
      removed: removed!,
      views: reconcileLawyerInstructions(state.items, snapshot, ledger),
    };
  }

  /**
   * Restores a recently deleted task verbatim (same id, seq, links, createdAt, doneAt), validated through
   * `sanitizePersistedInstruction`. Used by the "Cofnij" toast action after delete.
   */
  restore(
    docId: string,
    id: string,
    snapshot: Pick<DocumentSnapshot, 'anchors' | 'trackedChanges' | 'comments'>,
    ledger: ReconcileLedger,
  ): { restored: LawyerInstruction; views: LawyerInstructionView[] } {
    const bucket = this.recentlyRemoved.get(docId);
    const entry = bucket?.get(id);
    if (!bucket || !entry) throw new LawyerTaskNotFoundError(id);

    const sanitized = sanitizePersistedInstruction(entry.item);
    if (!sanitized) {
      bucket.delete(id);
      throw new LawyerTaskValidationError('Nie udało się przywrócić usuniętego zadania.');
    }

    const state = this.tasks.get(docId) ?? { items: [], seq: 0 };
    if (state.items.some((item) => item.id === sanitized.id)) {
      bucket.delete(id);
      return {
        restored: state.items.find((item) => item.id === sanitized.id)!,
        views: reconcileLawyerInstructions(state.items, snapshot, ledger),
      };
    }
    if (state.items.length >= LAWYER_TASK_LIMITS.maxTasks) {
      throw new LawyerTaskValidationError(
        `Osiągnięto limit zadań dla Asystenta dla tego dokumentu (${LAWYER_TASK_LIMITS.maxTasks}).`,
      );
    }

    const insertAt = Math.max(0, Math.min(entry.index, state.items.length));
    state.items.splice(insertAt, 0, sanitized);
    if (sanitized.seq > state.seq) state.seq = sanitized.seq;
    this.tasks.set(docId, state);
    bucket.delete(id);
    if (bucket.size === 0) this.recentlyRemoved.delete(docId);

    return {
      restored: sanitized,
      views: reconcileLawyerInstructions(state.items, snapshot, ledger),
    };
  }

  clearDone(
    docId: string,
    snapshot: Pick<DocumentSnapshot, 'anchors' | 'trackedChanges' | 'comments'>,
    ledger: ReconcileLedger,
  ): { removedCount: number; views: LawyerInstructionView[] } {
    const state = this.tasks.get(docId);
    if (!state || state.items.length === 0) return { removedCount: 0, views: [] };
    const beforeViews = reconcileLawyerInstructions(state.items, snapshot, ledger);
    const doneIds = new Set(beforeViews.filter((view) => view.status === 'done').map((view) => view.id));
    if (doneIds.size === 0) return { removedCount: 0, views: beforeViews };
    const beforeCount = state.items.length;
    state.items = state.items.filter((item) => !doneIds.has(item.id));
    return {
      removedCount: beforeCount - state.items.length,
      views: reconcileLawyerInstructions(state.items, snapshot, ledger),
    };
  }

  /**
   * Fail-open post-commit linking of a proposal (change or comment) to lawyer tasks.
   * Never throws or refuses a valid proposal due to an unknown/invalid instructionId.
   */
  linkProposal(
    docId: string,
    rawInstructionIds: unknown,
    link: { kind: 'change' | 'comment'; id: string; docRevision: number; outcome?: 'pending' | 'accepted' | 'rejected' },
    now = new Date(),
  ): { linkedInstructionIds: string[]; instructionWarnings: string[]; changed: boolean } {
    if (!Array.isArray(rawInstructionIds) || rawInstructionIds.length === 0) {
      return { linkedInstructionIds: [], instructionWarnings: [], changed: false };
    }
    const state = this.tasks.get(docId);
    const byId = new Map((state?.items ?? []).map((item) => [item.id, item]));
    const seen = new Set<string>();
    const linkedInstructionIds: string[] = [];
    const instructionWarnings: string[] = [];
    let changed = false;
    const iso = now.toISOString();

    for (const raw of rawInstructionIds) {
      if (typeof raw !== 'string') continue;
      const id = raw.trim();
      if (!id || seen.has(id)) continue;
      seen.add(id);
      const task = byId.get(id);
      if (!task) {
        instructionWarnings.push(
          `Nie znaleziono zadania dla Asystenta o identyfikatorze „${id}” — propozycję zastosowano bez powiązania z tym zadaniem.`,
        );
        continue;
      }
      const links = task.links ?? [];
      const existing = links.find((entry) => entry.kind === link.kind && entry.id === link.id);
      if (!existing) {
        links.push({
          kind: link.kind,
          id: link.id,
          at: iso,
          docRevision: link.docRevision,
          ...(link.kind === 'change' ? { outcome: link.outcome ?? 'pending' } : {}),
        });
        task.links = links;
        task.updatedAt = iso;
        changed = true;
      }
      linkedInstructionIds.push(id);
    }

    return { linkedInstructionIds, instructionWarnings, changed };
  }

  /**
   * Updates `outcome` on linked change entries when the lawyer accepts/approves or rejects changes.
   * Returns true if any task changed.
   */
  recordChangeOutcomes(
    docId: string,
    changeIds: readonly string[],
    outcome: 'accepted' | 'rejected',
    now = new Date(),
  ): boolean {
    if (changeIds.length === 0) return false;
    const state = this.tasks.get(docId);
    if (!state || state.items.length === 0) return false;
    const targets = new Set(changeIds);
    let changed = false;
    const iso = now.toISOString();
    for (const task of state.items) {
      if (!task.links || task.links.length === 0) continue;
      let taskMutated = false;
      for (const link of task.links) {
        if (link.kind === 'change' && targets.has(link.id) && link.outcome !== outcome) {
          link.outcome = outcome;
          taskMutated = true;
        }
      }
      if (taskMutated) {
        task.updatedAt = iso;
        changed = true;
      }
    }
    return changed;
  }

  clearDoc(docId: string): void {
    this.selections.delete(docId);
    this.tasks.delete(docId);
    this.recentlyRemoved.delete(docId);
  }

  // ------------------------------------------------------------------------------------------------------------------
  // Live push dispatch (`Wyślij do Asystenta` -> `tropword --wait-for-tasks`, Hub RAM only)
  // ------------------------------------------------------------------------------------------------------------------

  getLastDispatchSeq(): number {
    return this.dispatchSeq;
  }

  getListenerCount(docId?: string): number {
    const activeIds = new Set<string>();
    let anonymous = 0;
    for (const waiter of this.waiters) {
      if (docId && waiter.docId && waiter.docId !== docId) continue;
      if (waiter.watcherId) activeIds.add(waiter.watcherId);
      else anonymous += 1;
    }
    for (const [watcherId, entry] of this.warmWatchers) {
      if (docId && entry.docId && entry.docId !== docId) continue;
      activeIds.add(watcherId);
    }
    return activeIds.size + anonymous;
  }

  /** Number of live long-poll waiters from `tropword --claude-stop-hook` (`?client=claude-code`). */
  getClaudeHookListenerCount(docId?: string): number {
    let count = 0;
    for (const waiter of this.waiters) {
      if (waiter.client !== 'claude-code') continue;
      if (docId && waiter.docId && waiter.docId !== docId) continue;
      count += 1;
    }
    return count;
  }

  private notifyListenerCount(onCountChange?: (count: number) => void): void {
    if (!onCountChange) return;
    const count = this.getListenerCount();
    const claudeHookCount = this.getClaudeHookListenerCount();
    if (count !== this.lastReportedListenerCount || claudeHookCount !== this.lastReportedClaudeHookCount) {
      this.lastReportedListenerCount = count;
      this.lastReportedClaudeHookCount = claudeHookCount;
      onCountChange(count);
    }
  }

  private clearWarmWatcher(watcherId: string | undefined): void {
    if (!watcherId) return;
    const warm = this.warmWatchers.get(watcherId);
    if (warm) {
      clearTimeout(warm.timer);
      this.warmWatchers.delete(watcherId);
    }
  }

  waitForDispatch(options: {
    docId?: string;
    afterSeq?: number;
    watcherId?: string;
    client?: DispatchWaitClient;
    timeoutMs?: number;
    signal?: AbortSignal;
    onCountChange?: (count: number) => void;
  }): Promise<TaskDispatchEvent | null> {
    const { docId, watcherId, signal, onCountChange } = options;
    const client: DispatchWaitClient = options.client === 'claude-code' ? 'claude-code' : 'wait';
    const maxTimeoutMs = client === 'claude-code' ? 3_600_000 : 60_000;
    const timeoutMs = Math.max(100, Math.min(options.timeoutMs ?? 25_000, maxTimeoutMs));
    const nowMs = Date.now();

    // Prune stale recent dispatches (> 60 s old).
    while (this.recentDispatches.length > 0 && nowMs - this.recentDispatches[0]!.atMs > 60_000) {
      this.recentDispatches.shift();
    }

    // Reconnect clears any prior warm-grace timer for this watcherId.
    this.clearWarmWatcher(watcherId);

    // A `afterSeq` above this Hub's current dispatchSeq comes from before a Hub restart (or is invalid):
    // reset the baseline to 0 so a re-arming hook is never stalled by the reset sequence numbers.
    let effectiveAfterSeq = options.afterSeq;
    if (
      typeof effectiveAfterSeq === 'number' &&
      Number.isFinite(effectiveAfterSeq) &&
      effectiveAfterSeq > this.dispatchSeq
    ) {
      effectiveAfterSeq = 0;
    }

    // If a dispatch already occurred after `afterSeq`, deliver it immediately without parking.
    if (typeof effectiveAfterSeq === 'number' && Number.isFinite(effectiveAfterSeq)) {
      const pending = this.recentDispatches.find(
        (entry) => entry.event.dispatchSeq > effectiveAfterSeq && (!docId || entry.event.docId === docId),
      );
      if (pending) {
        this.notifyListenerCount(onCountChange);
        return Promise.resolve(pending.event);
      }
    }

    if (signal?.aborted) {
      this.notifyListenerCount(onCountChange);
      return Promise.resolve(null);
    }

    return new Promise<TaskDispatchEvent | null>((resolve) => {
      let settled = false;
      let timer: ReturnType<typeof setTimeout> | null = null;

      const finish = (event: TaskDispatchEvent | null, keepWarmOnTimeout: boolean) => {
        if (settled) return;
        settled = true;
        if (timer) clearTimeout(timer);
        if (signal) signal.removeEventListener('abort', onAbort);
        this.waiters.delete(entry);
        if (keepWarmOnTimeout && watcherId) {
          const graceTimer = setTimeout(() => {
            this.warmWatchers.delete(watcherId);
            this.notifyListenerCount(onCountChange);
          }, 3_000);
          graceTimer.unref?.();
          this.warmWatchers.set(watcherId, { docId, timer: graceTimer });
        } else {
          this.clearWarmWatcher(watcherId);
        }
        this.notifyListenerCount(onCountChange);
        resolve(event);
      };

      const onAbort = () => finish(null, false);

      const entry = {
        watcherId,
        docId,
        client,
        resolve: (event: TaskDispatchEvent | null) => finish(event, false),
        cleanup: () => finish(null, false),
      };

      this.waiters.add(entry);
      this.notifyListenerCount(onCountChange);

      if (signal) signal.addEventListener('abort', onAbort, { once: true });
      timer = setTimeout(() => finish(null, true), timeoutMs);
      timer.unref?.();
    });
  }

  dispatch(
    input: Omit<TaskDispatchEvent, 'dispatchSeq' | 'dispatchedAt'>,
    onCountChange?: (count: number) => void,
    now = new Date(),
  ): { event: TaskDispatchEvent; deliveredCount: number } {
    this.dispatchSeq += 1;
    const event: TaskDispatchEvent = {
      ...input,
      dispatchSeq: this.dispatchSeq,
      dispatchedAt: now.toISOString(),
    };
    this.recentDispatches.push({ event, atMs: now.getTime() });
    while (this.recentDispatches.length > 20) this.recentDispatches.shift();

    const matching = [...this.waiters].filter((w) => !w.docId || w.docId === event.docId);
    for (const waiter of matching) {
      waiter.resolve(event);
    }
    this.notifyListenerCount(onCountChange);
    return { event, deliveredCount: matching.length };
  }

  closeAllWaiters(): void {
    for (const [, warm] of this.warmWatchers) clearTimeout(warm.timer);
    this.warmWatchers.clear();
    for (const waiter of [...this.waiters]) waiter.cleanup();
    this.waiters.clear();
    this.lastReportedListenerCount = 0;
    this.lastReportedClaudeHookCount = 0;
  }
}
