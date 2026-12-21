/**
 * Zadania dla Asystenta (lawyer -> assistant working instructions), pure core.
 *
 * Two private things, both outside the Trop file contract and never written to any .docx / .pdf / session-log summary:
 *  - 1A `ActiveSelection`: the passage the lawyer has selected right now (Hub RAM only).
 *  - 1B `LawyerInstruction`: the lawyer's private task queue (persisted ONLY in X.asystent.session.json).
 *
 * This module has no I/O: it sanitises (caps, tolerant per-entry parsing), reconciles tasks with the current snapshot and the
 * D17 paragraph ledger, and formats the Polish copy helpers. These are NOT Word comments.
 */
import type {
  ActiveSelection,
  ActiveSelectionView,
  DocumentSnapshot,
  LawyerInstruction,
  LawyerInstructionLink,
  LawyerInstructionStatus,
  LawyerInstructionView,
  SnapshotAnchor,
} from './types';
import type { ParagraphIdLedger } from './stable-para-ids';

export const LAWYER_TASK_LIMITS = {
  maxTasks: 100,
  maxStableIds: 50,
  instruction: 2000,
  quote: 1000,
  affix: 40,
  /** How long the hub keeps a window's selection (1A) without an update. */
  selectionTtlMs: 2 * 60 * 60 * 1000,
  /** A selection older than this is reported as `stale: true` (still returned until the TTL). */
  selectionStaleMs: 5 * 60 * 1000,
} as const;

/** Character counter appears once the instruction text gets this close to the limit. */
export const LAWYER_TASK_COUNTER_THRESHOLD = 1600;

/** Inline notice shown when a paste had to be shortened to the instruction limit. */
export const LAWYER_TASK_PASTE_TRUNCATION_NOTICE =
  `Skrócono wklejony tekst do limitu ${LAWYER_TASK_LIMITS.instruction} znaków.`;

/** Counter label for a task instruction textarea above the threshold, or null when no counter is shown. */
export function instructionCharCounter(length: number): string | null {
  return length > LAWYER_TASK_COUNTER_THRESHOLD ? `${length}/${LAWYER_TASK_LIMITS.instruction} znaków` : null;
}

/** True when pasting `pasted` over the selected range of `current` would exceed the instruction limit. */
export function pasteExceedsInstructionLimit(
  current: string,
  selectionStart: number,
  selectionEnd: number,
  pasted: string,
): boolean {
  const start = Math.max(0, Math.min(selectionStart, current.length));
  const end = Math.max(start, Math.min(selectionEnd, current.length));
  return current.length - (end - start) + pasted.length > LAWYER_TASK_LIMITS.instruction;
}

const STABLE_ID_RE = /^pid_[0-9A-F]{8}$/;

/** Collapses every run of whitespace (incl. NBSP) to one space, trims. The one normal form for quote matching. */
export function normalizeTaskText(text: string): string {
  return text.replace(/[\s\u00a0]+/g, ' ').trim();
}

function clip(text: string, max: number): string {
  return text.length > max ? text.slice(0, max) : text;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value);
}

function cleanStableIds(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const out: string[] = [];
  for (const entry of raw) {
    if (typeof entry !== 'string') continue;
    const id = entry.toUpperCase().replace(/^PID_/, 'pid_');
    if (!STABLE_ID_RE.test(id) || out.includes(id)) continue;
    out.push(id);
    if (out.length >= LAWYER_TASK_LIMITS.maxStableIds) break;
  }
  return out;
}

function cleanIso(raw: unknown, fallback: string): string {
  return typeof raw === 'string' && !Number.isNaN(Date.parse(raw)) ? raw : fallback;
}

/** Tolerant sanitiser of a selection arriving over the WebSocket (never trusted: caps and shape are enforced here). */
export function sanitizeActiveSelection(raw: unknown, now = new Date()): ActiveSelection | null {
  if (!isRecord(raw)) return null;
  const stableIds = cleanStableIds(raw.stableIds);
  if (stableIds.length === 0) return null;
  const kind = raw.kind === 'caret' ? 'caret' : raw.kind === 'range' ? 'range' : null;
  if (!kind) return null;
  const quoteRaw = typeof raw.quote === 'string' ? raw.quote : '';
  const quote = clip(quoteRaw, LAWYER_TASK_LIMITS.quote);
  const docRevision = typeof raw.docRevision === 'number' && Number.isFinite(raw.docRevision) ? Math.trunc(raw.docRevision) : 0;
  return {
    kind,
    stableIds,
    quote: kind === 'caret' ? '' : quote,
    ...(raw.quoteTruncated === true || quoteRaw.length > quote.length ? { quoteTruncated: true } : {}),
    ...(typeof raw.prefix === 'string' && raw.prefix ? { prefix: clip(raw.prefix, LAWYER_TASK_LIMITS.affix) } : {}),
    ...(typeof raw.suffix === 'string' && raw.suffix ? { suffix: clip(raw.suffix, LAWYER_TASK_LIMITS.affix) } : {}),
    docRevision,
    ...(raw.windowHasUnsavedEdits === true ? { windowHasUnsavedEdits: true } : {}),
    // The hub's own clock, not the window's: ageing must not depend on the browser's clock.
    capturedAt: now.toISOString(),
  };
}

/** Normalised anchor shape taken from the window (a new task or a re-pin). */
export interface TaskAnchorInput {
  stableIds: string[];
  quote: string;
  prefix?: string;
  suffix?: string;
}

export function sanitizeTaskAnchor(raw: unknown): TaskAnchorInput | null {
  if (!isRecord(raw)) return null;
  const stableIds = cleanStableIds(raw.stableIds);
  if (stableIds.length === 0) return null;
  return {
    stableIds,
    quote: clip(typeof raw.quote === 'string' ? raw.quote : '', LAWYER_TASK_LIMITS.quote),
    ...(typeof raw.prefix === 'string' && raw.prefix ? { prefix: clip(raw.prefix, LAWYER_TASK_LIMITS.affix) } : {}),
    ...(typeof raw.suffix === 'string' && raw.suffix ? { suffix: clip(raw.suffix, LAWYER_TASK_LIMITS.affix) } : {}),
  };
}

/** Validates the text of a task: non-empty after trimming, <= 2000 characters. Returns the trimmed text or a Polish refusal. */
export function validateInstructionText(raw: unknown): { ok: true; text: string } | { ok: false; reason: string } {
  if (typeof raw !== 'string') return { ok: false, reason: 'Podaj treść zadania dla Asystenta.' };
  const text = raw.replace(/\r\n?/g, '\n').trim();
  if (!text) return { ok: false, reason: 'Treść zadania dla Asystenta nie może być pusta.' };
  if (text.length > LAWYER_TASK_LIMITS.instruction) {
    return { ok: false, reason: `Treść zadania jest za długa (najwyżej ${LAWYER_TASK_LIMITS.instruction} znaków).` };
  }
  return { ok: true, text };
}

function sanitizeLinks(raw: unknown): LawyerInstructionLink[] | undefined {
  if (!Array.isArray(raw)) return undefined;
  const out: LawyerInstructionLink[] = [];
  for (const entry of raw) {
    if (!isRecord(entry)) continue;
    if ((entry.kind !== 'change' && entry.kind !== 'comment') || typeof entry.id !== 'string' || !entry.id || entry.id.length > 200) continue;
    out.push({
      kind: entry.kind,
      id: entry.id,
      at: cleanIso(entry.at, new Date(0).toISOString()),
      docRevision: typeof entry.docRevision === 'number' && Number.isFinite(entry.docRevision) ? Math.trunc(entry.docRevision) : 0,
      ...(entry.outcome === 'pending' || entry.outcome === 'accepted' || entry.outcome === 'rejected' ? { outcome: entry.outcome } : {}),
    });
    if (out.length >= 200) break;
  }
  return out.length > 0 ? out : undefined;
}

/** One persisted entry -> a clean LawyerInstruction, or null when it is beyond repair (that entry alone is dropped). */
export function sanitizePersistedInstruction(raw: unknown): LawyerInstruction | null {
  if (!isRecord(raw)) return null;
  if (typeof raw.id !== 'string' || !raw.id || raw.id.length > 80) return null;
  const text = validateInstructionText(raw.instruction);
  if (!text.ok) return null;
  const seq = typeof raw.seq === 'number' && Number.isInteger(raw.seq) && raw.seq > 0 ? raw.seq : null;
  if (seq === null) return null;
  const rawAnchor = isRecord(raw.anchor) ? raw.anchor : null;
  const stableIds = cleanStableIds(rawAnchor?.stableIds);
  if (!rawAnchor || stableIds.length === 0) return null;
  const epoch = new Date(0).toISOString();
  const createdAt = cleanIso(raw.createdAt, epoch);
  const links = sanitizeLinks(raw.links);
  return {
    id: raw.id,
    seq,
    instruction: text.text,
    anchor: {
      stableIds,
      quote: clip(typeof rawAnchor.quote === 'string' ? rawAnchor.quote : '', LAWYER_TASK_LIMITS.quote),
      ...(typeof rawAnchor.prefix === 'string' && rawAnchor.prefix ? { prefix: clip(rawAnchor.prefix, LAWYER_TASK_LIMITS.affix) } : {}),
      ...(typeof rawAnchor.suffix === 'string' && rawAnchor.suffix ? { suffix: clip(rawAnchor.suffix, LAWYER_TASK_LIMITS.affix) } : {}),
      ...(typeof rawAnchor.textHash === 'string' && /^[0-9a-f]{12}$/.test(rawAnchor.textHash) ? { textHash: rawAnchor.textHash } : {}),
    },
    locationLabelAtPin: clip(typeof raw.locationLabelAtPin === 'string' ? raw.locationLabelAtPin : '', 200),
    docRevisionAtPin: typeof raw.docRevisionAtPin === 'number' && Number.isFinite(raw.docRevisionAtPin) ? Math.trunc(raw.docRevisionAtPin) : 0,
    createdAt,
    updatedAt: cleanIso(raw.updatedAt, createdAt),
    ...(typeof raw.doneAt === 'string' && !Number.isNaN(Date.parse(raw.doneAt)) ? { doneAt: raw.doneAt } : {}),
    ...(links ? { links } : {}),
  };
}

/**
 * Tolerant loader of the sidecar field: one malformed entry never bricks the sidecar (it is skipped), duplicates by id keep the
 * first, the list is capped, and `seq` never goes below the highest seq present (so a number is never reused).
 */
export function parsePersistedInstructions(rawList: unknown, rawSeq: unknown): { items: LawyerInstruction[]; seq: number } {
  const items: LawyerInstruction[] = [];
  const ids = new Set<string>();
  if (Array.isArray(rawList)) {
    for (const raw of rawList) {
      const item = sanitizePersistedInstruction(raw);
      if (!item || ids.has(item.id)) continue;
      ids.add(item.id);
      items.push(item);
      if (items.length >= LAWYER_TASK_LIMITS.maxTasks) break;
    }
  }
  items.sort((a, b) => a.seq - b.seq);
  const persistedSeq = typeof rawSeq === 'number' && Number.isInteger(rawSeq) && rawSeq >= 0 ? rawSeq : 0;
  const seq = Math.max(persistedSeq, ...items.map((item) => item.seq), 0);
  return { items, seq };
}

// --------------------------------------------------------------------------------------------------------------------
// Reconciliation
// --------------------------------------------------------------------------------------------------------------------

type ReconcileSnapshot = Pick<DocumentSnapshot, 'anchors' | 'trackedChanges' | 'comments'>;
type ReconcileLedger = Pick<ParagraphIdLedger, 'removed'> | undefined;

function quoteSegments(quote: string): string[] {
  return quote
    .split('\n')
    .map(normalizeTaskText)
    .filter((segment) => segment.length > 0);
}

function paragraphsContainQuote(paragraphs: readonly SnapshotAnchor[], quote: string): boolean {
  const segments = quoteSegments(quote);
  if (segments.length === 0) return true;
  const texts = paragraphs.map((paragraph) => normalizeTaskText(paragraph.visibleText));
  return segments.every((segment) => texts.some((text) => text.includes(segment)));
}

/** The only paragraph whose text holds the whole (first segment of the) quote, when exactly one does and the quote is specific enough. */
function uniqueQuoteParagraph(anchors: readonly SnapshotAnchor[], quote: string): SnapshotAnchor | undefined {
  const first = quoteSegments(quote)[0];
  if (!first || first.length < 12) return undefined;
  let found: SnapshotAnchor | undefined;
  for (const anchor of anchors) {
    if (!anchor.stableId) continue;
    if (!normalizeTaskText(anchor.visibleText).includes(first)) continue;
    if (found) return undefined;
    found = anchor;
  }
  return found;
}

interface ResolvedParagraph {
  anchor: SnapshotAnchor;
  mergedInto?: string;
}

function resolveTaskParagraphs(task: LawyerInstruction, anchorsByStable: Map<string, SnapshotAnchor>, anchors: readonly SnapshotAnchor[], ledger: ReconcileLedger): ResolvedParagraph[] {
  const resolved: ResolvedParagraph[] = [];
  const seen = new Set<string>();
  for (const stableId of task.anchor.stableIds) {
    let anchor = anchorsByStable.get(stableId);
    let mergedInto: string | undefined;
    if (!anchor) {
      // Follow the D17 ledger: a paragraph merged into its neighbour continues there (one hop per ledger entry, bounded).
      let cursor = ledger?.removed[stableId];
      let hops = 0;
      while (cursor && hops < 8) {
        hops += 1;
        if (cursor.kind === 'merged' && cursor.into) {
          const target = anchorsByStable.get(cursor.into);
          if (target) {
            anchor = target;
            mergedInto = cursor.into;
            break;
          }
          cursor = ledger?.removed[cursor.into];
        } else break;
      }
    }
    if (anchor?.stableId && !seen.has(anchor.stableId)) {
      seen.add(anchor.stableId);
      resolved.push({ anchor, ...(mergedInto ? { mergedInto } : {}) });
    }
  }
  if (resolved.length === 0 && task.anchor.quote) {
    const unique = uniqueQuoteParagraph(anchors, task.anchor.quote);
    if (unique) resolved.push({ anchor: unique });
  }
  return resolved;
}

/**
 * Derived status of one task. `doneAt` always wins (the lawyer's explicit decision). Otherwise the links decide:
 *  - any linked proposal still open in the document, or a linked thread still unresolved  -> `proposed`;
 *  - none open, at least one proposal accepted (or a linked thread resolved)              -> `done`;
 *  - none open, every proposal rejected / vanished                                        -> `open` again.
 */
export function deriveInstructionStatus(
  task: LawyerInstruction,
  snapshot: Pick<DocumentSnapshot, 'trackedChanges' | 'comments'>,
): { status: LawyerInstructionStatus; linkedChangeIds: string[]; linkedCommentIds: string[] } {
  const openChanges = new Set(snapshot.trackedChanges.map((change) => change.changeId));
  const commentsById = new Map<string, { resolved: boolean }>();
  for (const comment of snapshot.comments) {
    const entry = { resolved: comment.resolved === true };
    commentsById.set(comment.id, entry);
    if (comment.stableId) commentsById.set(comment.stableId, entry);
  }
  const linkedChangeIds: string[] = [];
  const linkedCommentIds: string[] = [];
  let anyOpen = false;
  let anyAccepted = false;
  for (const link of task.links ?? []) {
    if (link.kind === 'change') {
      if (link.outcome === 'accepted') anyAccepted = true;
      else if (link.outcome === 'rejected') continue;
      else if (openChanges.has(link.id)) {
        anyOpen = true;
        linkedChangeIds.push(link.id);
      }
    } else {
      const thread = commentsById.get(link.id);
      if (!thread) continue;
      linkedCommentIds.push(link.id);
      if (thread.resolved) anyAccepted = true;
      else anyOpen = true;
    }
  }
  const status: LawyerInstructionStatus = task.doneAt ? 'done' : anyOpen ? 'proposed' : anyAccepted ? 'done' : 'open';
  return { status, linkedChangeIds, linkedCommentIds };
}

/** Resolves every task against the current snapshot (+ the D17 ledger) into the views the window and the agent read. */
export function reconcileLawyerInstructions(
  tasks: readonly LawyerInstruction[],
  snapshot: ReconcileSnapshot,
  ledger: ReconcileLedger,
): LawyerInstructionView[] {
  if (tasks.length === 0) return [];
  const anchorsByStable = new Map<string, SnapshotAnchor>();
  for (const anchor of snapshot.anchors) if (anchor.stableId) anchorsByStable.set(anchor.stableId, anchor);
  return tasks.map((task): LawyerInstructionView => {
    const resolved = resolveTaskParagraphs(task, anchorsByStable, snapshot.anchors, ledger);
    const { status, linkedChangeIds, linkedCommentIds } = deriveInstructionStatus(task, snapshot);
    let anchorState: LawyerInstructionView['anchorState'] = 'ok';
    if (resolved.length === 0) anchorState = 'missing';
    else if (task.anchor.quote && !paragraphsContainQuote(resolved.map((entry) => entry.anchor), task.anchor.quote)) anchorState = 'text_changed';
    // A proposal already answers the task (or the lawyer closed it): a drifted quote is no longer a warning (missing stays one).
    if (anchorState === 'text_changed' && status !== 'open') anchorState = 'ok';
    const first = resolved[0]?.anchor;
    const merged = resolved.find((entry) => entry.mergedInto)?.mergedInto;
    return {
      id: task.id,
      seq: task.seq,
      instruction: task.instruction,
      status,
      stableIds: [...task.anchor.stableIds],
      ...(first ? { anchorId: first.anchorId } : {}),
      locationLabel: first?.locationLabel || task.locationLabelAtPin,
      quote: task.anchor.quote,
      ...(task.anchor.prefix ? { prefix: task.anchor.prefix } : {}),
      ...(task.anchor.suffix ? { suffix: task.anchor.suffix } : {}),
      anchorState,
      ...(merged ? { mergedIntoStableId: merged } : {}),
      createdAt: task.createdAt,
      updatedAt: task.updatedAt,
      ...(linkedChangeIds.length > 0 ? { linkedChangeIds } : {}),
      ...(linkedCommentIds.length > 0 ? { linkedCommentIds } : {}),
    };
  });
}

/** Cheap structural equality of two view lists (used to emit `doc:instructions` only when something a window shows changed). */
export function sameInstructionViews(a: readonly LawyerInstructionView[] | undefined, b: readonly LawyerInstructionView[] | undefined): boolean {
  return JSON.stringify(a ?? []) === JSON.stringify(b ?? []);
}

/** The 1A selection as the agent reads it, with its place named and its age. Returns undefined past the TTL. */
export function viewActiveSelection(
  selection: ActiveSelection,
  anchors: readonly SnapshotAnchor[],
  now = Date.now(),
): ActiveSelectionView | undefined {
  const captured = Date.parse(selection.capturedAt);
  const ageMs = Number.isFinite(captured) ? Math.max(0, now - captured) : 0;
  if (ageMs > LAWYER_TASK_LIMITS.selectionTtlMs) return undefined;
  const first = anchors.find((anchor) => anchor.stableId === selection.stableIds[0]);
  return {
    ...selection,
    ...(first ? { anchorId: first.anchorId, locationLabel: first.locationLabel } : {}),
    ageSeconds: Math.round(ageMs / 1000),
    stale: ageMs > LAWYER_TASK_LIMITS.selectionStaleMs,
  };
}

export const LAWYER_INSTRUCTIONS_NOTE =
  'Zadania dla Asystenta to prywatne zadania robocze prawnika (nie są komentarzami Worda i nie trafiają do żadnego pliku). ' +
  'lawyerSelection to fragment, który prawnik ma w tej chwili zaznaczony w oknie. Zrealizuj zadanie narzędziami propose_* i podaj instructionIds, aby powiązać propozycję z zadaniem.';

// --------------------------------------------------------------------------------------------------------------------
// Copy helpers (Polish Markdown for pasting into the assistant's chat)
// --------------------------------------------------------------------------------------------------------------------

function quoteBlock(quote: string, max = 400): string {
  const flat = normalizeTaskText(quote);
  if (!flat) return '';
  const shown = flat.length > max ? `${flat.slice(0, max).trimEnd()}…` : flat;
  return `> „${shown}”`;
}

/** Clean Markdown of the open tasks for the assistant (the header button “Kopiuj dla Asystenta (N)”). */
export function formatTasksForAssistant(
  fileName: string,
  docRevision: number,
  tasks: readonly Pick<LawyerInstructionView, 'id' | 'seq' | 'instruction' | 'locationLabel' | 'stableIds' | 'quote' | 'status'>[],
): string {
  const lines: string[] = [];
  lines.push(`## Zadania dla Asystenta — ${fileName} (wersja ${docRevision})`);
  lines.push('');
  lines.push('Przeczytaj dokument (inspect_document) i zrealizuj poniższe zadania narzędziami propose_*. Przy każdej propozycji podaj instructionIds z identyfikatorem zadania.');
  for (const task of tasks) {
    lines.push('');
    lines.push(`### Zadanie #${task.seq} — ${task.locationLabel || 'bez miejsca'}`);
    lines.push(`- instructionId: ${task.id}`);
    if (task.stableIds.length > 0) lines.push(`- stableId: ${task.stableIds.join(', ')}`);
    const quote = quoteBlock(task.quote);
    if (quote) lines.push(quote);
    lines.push('');
    lines.push(task.instruction);
  }
  return `${lines.join('\n')}\n`;
}

/** One-line reference to a passage (the pill's ⎘ button “Kopiuj odnośnik dla Asystenta”). */
export function formatSelectionReference(locationLabel: string, stableId: string | string[], quote: string): string {
  const ids = Array.isArray(stableId) ? stableId.join(', ') : stableId;
  const quoted = quoteBlock(quote, 300);
  return [`Fragment dokumentu: ${locationLabel || 'bez miejsca'} (stableId: ${ids})`, ...(quoted ? [quoted] : [])].join('\n');
}
