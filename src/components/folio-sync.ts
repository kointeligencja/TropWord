/**
 * R3b/R3c/R3d: the state machine of the folio window (save, flush, reload, conflict), without React and without a
 * browser, so the races can be tested with fake timing (src/components/folio-sync*.test.ts). `FolioDocumentView`
 * only wires folio's DocxEditor and the hub client to it.
 *
 * R3d: the guarantee is based on content, not on events (keyboard, IME, native insertText, redo, paste, drop,
 * toolbar and context menu all change the same document):
 * - `savedSnap` is a snapshot of the content the hub holds (taken at every successful save, right before the
 *   editor serializes, and at every install); the window is dirty when the live content differs from it;
 * - every path that puts hub bytes into the editor goes through `install`: it takes a snapshot when the load starts
 *   (for a confirmed reload: at the confirmation) and compares the live content with it right before installing;
 *   a difference means something was typed: nothing is installed, the window keeps its content and shows the
 *   conflict (for a confirmed reload with a sentence that says so);
 * - the editor port turns editing off while it installs and returns the snapshot of what it installed; right before
 *   "saved" the live content is compared with it; a difference keeps the content and saves it on the old base
 *   revision (the hub answers 409; the conflict is visible);
 * - loads run one at a time; the base revision comes only from the installed response (R3c item 2);
 * - the flush acknowledgement lists the paragraphs that differ from the last bytes the hub holds, from a diff of
 *   content that did not change while it was computed (else recomputed once, then "unknown");
 * - doc:revision events produced by the window's own save in flight are not conflicts (R3b item 6).
 *
 * R3e: the baseline is only ever content the hub installed or confirmed. folio creates its editing view lazily; until
 * a baseline exists for a view the window counts as dirty (its first edit is sent to the hub, and "saved" shows only
 * after the hub's answer); with no editing view at all nothing can have been typed.
 *
 * R3f: every save is checked against the bytes the hub holds for the window: a package that would change any part
 * other than the body (story-guard.ts) is not sent; the window keeps its content and shows why. `leave()` saves
 * pending edits and waits for the hub's answer before the window may be left (document switch, reload).
 *
 * R3h: a save the part check refused is shown, but never blocks the next save (the next valid edit saves). A save that
 * fails (5xx, network error, no answer within SAVE_TIMEOUT_MS) is never left as "saving": the status is "failed"
 * (visible) and the save is retried with backoff until it succeeds.
 *
 * R3n D3a + B1 (owner decision D3): while an assistant operation is loaded into the window the lawyer's typing is held,
 * not refused: the hold starts at the hub's editor:flush (before the window saves, so typing never makes the window
 * dirty against the revision that is coming) or at a doc:revision, and ends after the install of the new revision,
 * after the hub's editor:release when no revision came (a refused operation), or after HOLD_MAX_MS at the latest.
 * When it ends the component types the held input at the caret (`onHeldInput`).
 */
import type { EditorSaveOutcome } from '../api/hub-client';
import { docxDirtyParagraphs } from './dirty-paragraphs';
import { docxForeignPartChanges, FOREIGN_PART_MESSAGE } from './story-guard';
import { msg, t } from '../i18n';

/**
 * PR 6: User Timing around the steps of a save (`tropword:editor.save`, `tropword:foreignParts`, `tropword:editorSave`),
 * visible in the browser's performance panel. Never throws and never changes the save: without the API it does nothing.
 */
let timingSeq = 0;
function timingStart(name: string): string | null {
  try {
    if (typeof performance === 'undefined' || typeof performance?.mark !== 'function' || typeof performance?.measure !== 'function') return null;
    const start = `tropword:${name}:start:${++timingSeq}`;
    performance.mark(start);
    return start;
  } catch {
    return null;
  }
}
function timingEnd(name: string, start: string | null): void {
  if (start === null) return;
  try {
    const measure = `tropword:${name}`;
    // Only the latest measure of each step is kept (a long session must not grow the timeline).
    if (typeof performance.clearMeasures === 'function') performance.clearMeasures(measure);
    performance.measure(measure, start);
    if (typeof performance.clearMarks === 'function') performance.clearMarks(start);
  } catch {
    // timing is never a reason to fail a save
  }
}

export const AUTOSAVE_IDLE_MS = 800;

export interface EditorPort {
  /** Serializes the live content (the bytes of a save). */
  save(): Promise<ArrayBuffer | null>;
  /**
   * Installs hub bytes. Editing is off from the call until the new content is shown; resolves with the snapshot of
   * the content it installed.
   */
  load(bytes: ArrayBuffer): Promise<unknown>;
  /** Synchronous snapshot of the live content (folio: the ProseMirror document, which is immutable). */
  snapshot(): unknown;
  /** The two snapshots hold the same content. */
  same(a: unknown, b: unknown): boolean;
}

/** paraIds of the paragraphs with edits the hub does not hold, or `unknown` when the window cannot tell. */
export type PendingParagraphs = string[] | 'unknown';

export interface HubPort {
  /** `savedFrom`: SHA-256 (hex) of the window bytes the hub received for this revision, when a window save made it. */
  getWorkingCopy(): Promise<{ bytes: ArrayBuffer; docRevision: number; savedFrom?: string }>;
  editorSave(baseRevision: number, bytes: ArrayBuffer): Promise<EditorSaveOutcome>;
  ack(flushId: string, pending: PendingParagraphs): void;
}

export interface TimerPort {
  set(fn: () => void, ms: number): unknown;
  clear(handle: unknown): void;
}

export type SaveStatus = 'saved' | 'dirty' | 'saving' | 'failed';

export interface SyncView {
  status: SaveStatus;
  conflict: { reason: string } | null;
  revision: number;
  /** R3n D3a: the lawyer's typing is held while an assistant operation is loaded. */
  holding?: boolean;
}

export type DirtyParagraphs = (current: ArrayBuffer, saved: ArrayBuffer) => Promise<string[] | null>;

/** Parts outside the body that differ between the outgoing bytes and the hub's copy (null: cannot tell). */
export type ForeignParts = (outgoing: ArrayBuffer, hubCopy: ArrayBuffer, lawyer?: string) => Promise<string[] | null>;

export const LEAVE_TIMEOUT_MS = 10_000;
/** R3n D3a: the longest the window holds typing for one assistant operation (it usually takes under 1 s). */
export const HOLD_MAX_MS = 5_000;
/** R3h: a save without an answer in this time counts as failed (and is retried). */
export const SAVE_TIMEOUT_MS = 15_000;
/** R3h: retry delays after failed saves: 1 s, 2 s, 4 s … at most 30 s. */
export const retryDelayMs = (failures: number) => Math.min(30_000, 1000 * 2 ** Math.max(0, failures - 1));

export const RELOAD_CONFIRM_MESSAGE = (revision: number) =>
  t`Wczytanie wersji z Hubu zastąpi treść okna. Poprawki wpisane w oknie po ostatnim udanym zapisie w Hubie (wersja ${revision}) nie są w Hubie i znikną z okna. Jeśli chcesz je zachować, najpierw pobierz swoją wersję (.docx). Wczytać wersję z Hubu?`;

export const NEWER_IN_HUB_MESSAGE = (hubRevision: number, revision: number) =>
  t`Hub ma nowszą wersję dokumentu (wersja ${hubRevision}), a okno ma niezapisane poprawki wersji ${revision}. Okno nie wczytało nowej wersji, żeby nie usunąć Twoich poprawek; pobierz swoją wersję albo wczytaj wersję z Hubu.`;

export const RELOAD_ABORTED_MESSAGE =
  msg('Nie wczytano wersji z Hubu: po potwierdzeniu treść okna się zmieniła (porównano treść okna z chwili potwierdzenia z treścią tuż przed wczytaniem). Okno zachowało całą swoją treść (także poprawki sprzed potwierdzenia); pobierz swoją wersję albo wczytaj wersję z Hubu ponownie.');

/** No baseline for the current editing view yet (folio created it lazily, after the window attached). */
const UNKNOWN = Symbol('unknown baseline');

const sameBytes = (a: ArrayBuffer, b: ArrayBuffer) => {
  if (a.byteLength !== b.byteLength) return false;
  const x = new Uint8Array(a);
  const y = new Uint8Array(b);
  for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return false;
  return true;
};

const sha256Hex = async (bytes: ArrayBuffer) =>
  [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map((b) => b.toString(16).padStart(2, '0')).join('');

/**
 * R3l: the hub's working copy came from exactly these window bytes: the same bytes, or (the hub normalizes what it
 * stores, e.g. adds paraIds) the hash of the bytes it received for that revision.
 */
const holds = async (hub: { bytes: ArrayBuffer; savedFrom?: string }, sent: ArrayBuffer) =>
  sameBytes(hub.bytes, sent) || (!!hub.savedFrom && hub.savedFrom === (await sha256Hex(sent)));

export class FolioSync {
  private editor: EditorPort | null = null;
  /** Revision of the bytes the window edits (the baseRevision of its next save). */
  private revision = 0;
  /** Snapshot of the content the hub holds for the window (installed or confirmed by the hub), or UNKNOWN. */
  private savedSnap: unknown = UNKNOWN;
  /** The bytes the hub holds for what the window shows: the last applied save, or the installed bytes. */
  private savedBytes: ArrayBuffer | null = null;
  /** R3k/R3l: the last save that failed or got no answer (it may still reach the hub): its bytes and the content. */
  private timedOut: { bytes: ArrayBuffer; snap: unknown } | null = null;
  private timer: unknown = null;
  private suppressedSnap: unknown = undefined;
  private saving: Promise<void> | null = null;
  /** Highest doc:revision that arrived while the window's own save was in flight. */
  private heldRevision = 0;
  /** Loads run one after another. */
  private loads: Promise<unknown> = Promise.resolve();
  private loading = 0;
  /** Newest revision announced by the hub. */
  private wanted = 0;
  /**
   * `rejectedSnap` (QA R4): set when the hub refused the content itself (422, not a newer revision). Such a refusal no
   * longer blocks the window for good: it clears when the content is back to what the hub holds, and other content is
   * sent again; the very content the hub refused is not resent.
   */
  private conflict: { reason: string; rejectedSnap?: unknown } | null = null;
  /** R3h: the last save was refused by the part check; shown, but the next save is attempted. */
  private refusal: { reason: string } | null = null;
  /** R3h: failed saves in a row (5xx, network, timeout); reset by a successful save. */
  private failures = 0;
  private status: SaveStatus = 'saved';
  /** R3n D3a: typing is held for an assistant operation (see the header). */
  private holding = false;
  private holdTimer: unknown = null;
  private heldInput: () => void = () => undefined;
  /** R3o S1: the assistant operations (flushIds) the hold waits for; each ends with its own editor:release. */
  private holdOps = new Set<string>();
  /** R3o B1: the hold limit passed while hub bytes were being installed: the hold ends when the install ends. */
  private holdExpired = false;

  constructor(
    private readonly hub: HubPort,
    private readonly timers: TimerPort,
    private readonly onView: (view: SyncView) => void = () => undefined,
    private readonly confirm: (message: string) => boolean = () => false,
    private readonly dirtyParagraphs: DirtyParagraphs = docxDirtyParagraphs,
    private readonly foreignParts: ForeignParts = docxForeignPartChanges,
    /** R3n: the window's author; the comments of this author may change in the window, those of others may not. */
    private lawyer?: string,
  ) {}

  setLawyer(author: string): void {
    this.lawyer = author;
  }

  /** P3000: the last view handed to `onView`; an identical view is not handed again (no re-render per keystroke). */
  private lastView: SyncView | null = null;

  private publish(): void {
    const view: SyncView = { status: this.status, conflict: this.conflict ?? this.refusal, revision: this.revision, holding: this.holding };
    const last = this.lastView;
    if (last && last.status === view.status && last.conflict === view.conflict && last.revision === view.revision && last.holding === view.holding) return;
    this.lastView = view;
    this.onView(view);
  }

  /** R3n D3a: called when a hold ends; the component types the input it held. */
  onHeldInput(fn: () => void): void {
    this.heldInput = fn;
  }

  /** R3n D3a: the lawyer's typing is held (the component queues it instead of letting it reach the editor). */
  isHolding(): boolean {
    return this.holding;
  }

  private beginHold(op?: string): void {
    if (!this.editor) return;
    if (op) this.holdOps.add(op);
    if (this.holdTimer !== null) this.timers.clear(this.holdTimer);
    this.holdTimer = this.timers.set(() => {
      this.holdTimer = null;
      this.holdOps.clear();
      // R3o B1: never while the editor installs (it cannot take the input yet): right after the install instead.
      if (this.loading > 0) {
        this.holdExpired = true;
        return;
      }
      this.endHold();
    }, HOLD_MAX_MS);
    if (!this.holding) {
      this.holding = true;
      this.publish();
    }
  }

  private endHold(): void {
    if (this.holdTimer !== null) this.timers.clear(this.holdTimer);
    this.holdTimer = null;
    this.holdOps.clear();
    this.holdExpired = false;
    if (!this.holding) return;
    this.holding = false;
    this.publish();
    this.heldInput();
  }

  /**
   * R3n D3a / R3o S1: the hub's editor:release of operation `op` (its flushId) ended. The hold ends when no operation
   * it waits for is running, no save is pending and every revision announced is installed (else the install, or the
   * flush after its save, ends it).
   * R3p S1: a release without a flushId names no operation: it never ends the hold of a tagged operation (that hold
   * ends with its own release, or at the HOLD_MAX_MS limit); it ends only a hold that waits for no operation.
   */
  onRelease(op?: string): void {
    if (op !== undefined) this.holdOps.delete(op);
    this.endHoldIfIdle();
  }

  private endHoldIfIdle(): void {
    if (this.holdOps.size > 0 || this.loading > 0 || this.saving || this.wanted > this.revision || this.heldRevision > this.revision) return;
    this.endHold();
  }

  /** The revision of the bytes the window edits. */
  currentRevision(): number {
    return this.revision;
  }

  /**
   * QA P1-1: after the WebSocket comes back, the hub's revision is read over HTTP (the `doc:revision` sent while it
   * was down is lost). A newer revision is loaded exactly as a `doc:revision` would be (unsaved edits are never
   * overwritten: they become a visible conflict); the same or an older one changes nothing. True when a load started.
   */
  async catchUp(hubRevision: number): Promise<boolean> {
    if (!Number.isFinite(hubRevision) || hubRevision <= Math.max(this.revision, this.wanted, this.heldRevision)) return false;
    await this.onRevision(hubRevision);
    return true;
  }

  /** R3o B4: the live content (to compare with it later, e.g. when the comparison of a conflict was made). */
  liveSnapshot(): unknown {
    return this.live();
  }

  private live(): unknown {
    return this.editor?.snapshot();
  }

  /**
   * The live content differs from what the hub holds. Never adopts the live content as the baseline (R3e): with no
   * baseline for an existing view the answer is "dirty", so the next save goes to the hub.
   */
  private dirty(): boolean {
    if (!this.editor) return false;
    const live = this.live();
    if (live === null || live === undefined) return false; // no editing view: nothing can have been typed
    if (this.savedSnap === UNKNOWN || this.savedSnap === null || this.savedSnap === undefined) return true;
    return !this.editor.same(live, this.savedSnap);
  }

  /** The first bytes, before the editor exists (nothing can be typed yet). */
  async initialLoad(): Promise<ArrayBuffer> {
    const { bytes, docRevision } = await this.hub.getWorkingCopy();
    this.revision = docRevision;
    this.wanted = Math.max(this.wanted, docRevision);
    this.savedBytes = bytes;
    this.publish();
    return bytes;
  }

  /** The editor shows the bytes of `initialLoad`: its content (when it already has a view) is what the hub holds. */
  attach(editor: EditorPort | null): void {
    this.editor = editor;
    const snap = editor?.snapshot();
    this.savedSnap = snap === null || snap === undefined ? UNKNOWN : snap;
  }

  /**
   * folio created its editing view. The component calls this only when folio reports no unserialized edits in it,
   * i.e. the view shows exactly the installed bytes; then it becomes the baseline. Never after a baseline exists.
   */
  viewCreated(): void {
    if (this.savedSnap !== UNKNOWN || this.loading || this.saving) return;
    const snap = this.live();
    if (snap !== null && snap !== undefined) this.savedSnap = snap;
  }

  /** A change signal (folio's onChange or a DOM input event): status and autosave only; content decides. */
  onEdit(): void {
    if (this.suppressedSnap !== undefined) {
      const live = this.live();
      if (live !== null && live !== undefined && this.editor?.same(live, this.suppressedSnap)) return;
      this.suppressedSnap = undefined;
    }
    this.status = 'dirty';
    this.publish();
    this.scheduleSave();
  }

  /** folio's debounced onChange. */
  onEditorChange(): void {
    this.onEdit();
  }

  private scheduleSave(): void {
    if (this.timer !== null) this.timers.clear(this.timer);
    this.timer = this.timers.set(() => {
      this.timer = null;
      void this.save();
    }, AUTOSAVE_IDLE_MS);
  }

  async save(): Promise<void> {
    // A save in progress supersedes a scheduled autosave or retry.
    if (this.timer !== null) this.timers.clear(this.timer);
    this.timer = null;
    while (this.saving || this.loading) {
      if (this.saving) await this.saving;
      else await this.loads;
    }
    if (!this.editor) return;
    if (this.conflict?.rejectedSnap !== undefined) {
      const live = this.live();
      if (this.dirty() && live !== null && live !== undefined && this.editor.same(live, this.conflict.rejectedSnap)) return;
      this.conflict = null; // back to the hub's content, or new content: try again
      this.publish();
      // A revision announced while the refusal was shown is loaded now that the window holds the hub's content again.
      if (!this.dirty() && this.wanted > this.revision) {
        await this.onRevision(this.wanted);
        return;
      }
    }
    if (!this.dirty()) {
      if (!this.conflict && this.status !== 'saved') {
        this.status = 'saved';
        this.refusal = null;
        this.publish();
      }
      return;
    }
    if (this.conflict) return;
    const editor = this.editor;
    let resend = false;
    const run = (async () => {
      this.status = 'saving';
      this.publish();
      const snap = editor.snapshot(); // the content the serialization below holds
      const saveMark = timingStart('editor.save');
      let out: ArrayBuffer | null;
      try {
        out = await editor.save();
      } finally {
        timingEnd('editor.save', saveMark);
      }
      if (!out) {
        this.status = 'dirty';
        this.publish();
        return;
      }
      // R3f: only the body may change; anything else (a footnote, a header part, a route not known today) is refused.
      if (this.savedBytes) {
        const foreignMark = timingStart('foreignParts');
        let foreign: string[] | null;
        try {
          foreign = await this.foreignParts(out, this.savedBytes, this.lawyer);
        } finally {
          timingEnd('foreignParts', foreignMark);
        }
        if (foreign === null || foreign.length > 0) {
          this.refusal = { reason: FOREIGN_PART_MESSAGE(foreign) };
          this.status = 'dirty';
          this.publish();
          return;
        }
      }
      let res: EditorSaveOutcome;
      let timeout: unknown = null;
      try {
        const timedOut = new Promise<never>((_resolve, reject) => {
          timeout = this.timers.set(() => reject(new Error('timeout')), SAVE_TIMEOUT_MS);
        });
        const hubMark = timingStart('editorSave');
        try {
          res = await Promise.race([this.hub.editorSave(this.revision, out), timedOut]);
        } finally {
          timingEnd('editorSave', hubMark);
        }
      } catch {
        // R3h: 5xx, network error or no answer: visible "failed", retried with backoff; the content stays.
        this.timedOut = { bytes: out, snap };
        this.failures += 1;
        this.status = 'failed';
        this.publish();
        if (this.timer !== null) this.timers.clear(this.timer);
        this.timer = this.timers.set(() => {
          this.timer = null;
          void this.save();
        }, retryDelayMs(this.failures));
        return;
      } finally {
        this.timers.clear(timeout);
      }
      this.failures = 0;
      this.refusal = null;
      const late = this.timedOut;
      this.timedOut = null;
      if (res.status === 'stale' && late) {
        // R3k/R3l: an earlier save got no answer but may still have reached the hub. When the hub's revision came
        // from exactly these bytes, this content is saved; when it came from the earlier save, that save becomes the
        // base (bytes, content and revision together) and the current content is saved on top of it by the ordinary
        // save (same deadline and retries). Anything else stays a conflict.
        const hub = await this.hub.getWorkingCopy().catch(() => null);
        if (hub && (await holds(hub, out))) {
          res = { status: 'applied', docRevision: hub.docRevision };
        } else if (hub && (await holds(hub, late.bytes))) {
          this.adopt(hub.docRevision, late);
          resend = this.dirty();
          return;
        }
      }
      if (res.status === 'applied' || res.status === 'unchanged') {
        this.revision = res.docRevision;
        this.savedSnap = snap;
        this.suppressedSnap = undefined;
        this.savedBytes = out;
        this.status = this.dirty() ? 'dirty' : 'saved';
        if (this.status === 'dirty') this.scheduleSave();
      } else {
        // Nothing is dropped: the window keeps its content; the download takes the editor state at click time.
        this.conflict = { reason: 'reason' in res ? res.reason : '', ...(res.status === 'rejected' ? { rejectedSnap: snap } : {}) };
        this.status = 'dirty';
      }
      this.publish();
    })();
    this.saving = run.finally(() => {
      this.saving = null;
    });
    await this.saving;
    if (resend) {
      await this.save();
      return;
    }
    // A revision seen during the save that is newer than what the save produced belongs to someone else.
    const held = this.heldRevision;
    this.heldRevision = 0;
    if (held > this.revision) await this.onRevision(held);
  }

  async onFlush(flushId: string): Promise<void> {
    // R3n D3a: from here until the operation is loaded the lawyer's typing is held (typed afterwards, never lost).
    this.beginHold(flushId);
    if (this.timer !== null) this.timers.clear(this.timer);
    this.timer = null;
    let pending: PendingParagraphs = 'unknown';
    try {
      await this.save();
      pending = await this.pendingParagraphs();
    } finally {
      this.hub.ack(flushId, pending);
    }
    // R3o S1: the operation's release may have come while the save was pending.
    if (this.holding && !this.holdOps.has(flushId)) this.endHoldIfIdle();
  }

  /**
   * Every paragraph that differs from the bytes the hub holds for the window, from a diff of content that did not
   * change while it was computed (R3d); otherwise recomputed once, then "unknown".
   */
  private async pendingParagraphs(): Promise<PendingParagraphs> {
    const editor = this.editor;
    if (!editor || !this.dirty()) return [];
    for (let attempt = 0; attempt < 2; attempt++) {
      const snap = editor.snapshot();
      const current = await editor.save();
      if (!current || !this.savedBytes) return 'unknown';
      const ids = await this.dirtyParagraphs(current, this.savedBytes);
      if (editor.same(editor.snapshot(), snap)) return ids ?? 'unknown';
    }
    return 'unknown';
  }

  async onRevision(docRevision: number): Promise<void> {
    if (docRevision <= this.revision) return; // the window's own save, or older
    if (this.saving) {
      // Possibly the revision of the window's own save (R3b item 6): decide after its answer.
      this.heldRevision = Math.max(this.heldRevision, docRevision);
      return;
    }
    this.wanted = Math.max(this.wanted, docRevision);
    // R3n D3a: typing is held while the new revision is loaded; the last load to finish hands it back.
    this.beginHold();
    try {
      await this.loadRevision(docRevision);
    } finally {
      // R3o S1/B1: after the last load, unless an operation that has not been released yet still runs.
      if (this.loading === 0 && (this.holdExpired || this.holdOps.size === 0)) this.endHold();
    }
  }

  private async loadRevision(docRevision: number): Promise<void> {
    if (this.timedOut && !this.conflict) {
      // R3k/R3l: the revision of the window's own save that got no answer: when the hub's revision came from exactly
      // those bytes, that save becomes the base (bytes, content and revision together) and the current content is
      // compared with it and saved on top of it if it differs (e.g. an undo typed meanwhile). Not a conflict.
      const late = this.timedOut;
      const hub = await this.hub.getWorkingCopy().catch(() => null);
      if (hub && hub.docRevision >= docRevision && this.timedOut === late && !this.saving && (await holds(hub, late.bytes))) {
        this.timedOut = null;
        this.adopt(hub.docRevision, late);
        if (this.status === 'dirty') void this.save();
        return;
      }
    }
    if (this.dirty() || this.conflict) {
      this.showConflict(NEWER_IN_HUB_MESSAGE(docRevision, this.revision));
      return;
    }
    // The start snapshot is taken when this load runs (loads queue): the clean content it may replace.
    await this.enqueue(() => (this.wanted > this.revision ? this.install(this.live(), false) : Promise.resolve(false)));
  }

  /** R3l: every piece of "last saved" state together: the revision, its bytes and the content they hold. */
  private adopt(revision: number, saved: { bytes: ArrayBuffer; snap: unknown }): void {
    this.revision = revision;
    this.savedBytes = saved.bytes;
    this.savedSnap = saved.snap;
    this.conflict = null;
    this.status = this.dirty() ? 'dirty' : 'saved';
    this.publish();
  }

  private showConflict(reason: string): void {
    this.conflict ??= { reason };
    this.status = 'dirty';
    this.publish();
  }

  private enqueue(load: () => Promise<boolean>): Promise<boolean> {
    this.loading += 1;
    const run = this.loads.then(load).finally(() => {
      this.loading -= 1;
    });
    this.loads = run.catch(() => undefined);
    return run;
  }

  /**
   * The one place that puts hub bytes into the editor. `startSnap`: the content the load may replace (the clean
   * content for a doc:revision; the content at the confirmation for a confirmed reload).
   */
  private async install(startSnap: unknown, confirmed: boolean, exactRevision?: number): Promise<boolean> {
    while (this.saving) await this.saving;
    const editor = this.editor;
    if (!editor) return false;
    const changedSince = () => !editor.same(editor.snapshot(), startSnap);
    const abort = (hubRevision: number) => {
      if (confirmed) this.conflict = { reason: RELOAD_ABORTED_MESSAGE };
      this.showConflict(NEWER_IN_HUB_MESSAGE(hubRevision, this.revision));
      return false;
    };
    if (changedSince() || (!confirmed && (this.dirty() || this.conflict))) return abort(this.wanted);
    const { bytes, docRevision } = await this.hub.getWorkingCopy();
    if (docRevision < this.revision || (!confirmed && docRevision === this.revision)) return false;
    // R3p B4: a load bound to a revision (the one a comparison was made from) installs exactly that revision.
    if (exactRevision !== undefined && docRevision !== exactRevision) return false;
    // Right before installing: the content must still be the one the load started from.
    if (changedSince()) return abort(docRevision);
    const installed = await editor.load(bytes);
    if (!editor.same(editor.snapshot(), installed)) {
      // The content changed after the new bytes were shown. Keep it; the base stays the old revision, so the save
      // below gets 409 from the hub and the conflict is visible.
      this.conflict = null;
      this.status = 'dirty';
      this.publish();
      void this.save();
      return false;
    }
    this.revision = docRevision;
    this.savedSnap = installed;
    this.savedBytes = bytes;
    this.conflict = null;
    this.refusal = null;
    this.status = 'saved';
    this.publish();
    return true;
  }

  /** R3n D3c: the bytes the hub held for the window before a conflict (the base of the lawyer's unsaved edits). */
  baseBytes(): ArrayBuffer | null {
    return this.savedBytes;
  }

  /** R3n D3c: the hub's current version (shown next to the lawyer's edits). */
  hubCopy(): Promise<{ bytes: ArrayBuffer; docRevision: number }> {
    return this.hub.getWorkingCopy();
  }

  /**
   * R3n D3c: "Przenieś moje poprawki": installs the hub's version without asking (the caller has taken the lawyer's
   * edits and types them onto the new version, or shows them). Aborts, like a confirmed reload, if the content
   * changes meanwhile.
   * R3o B4 / R3p B4: bound to the comparison: only over the content it was made from (`startSnap`; any typing since
   * aborts it) and only the hub revision it was made against (`revision`; a later hub version is not installed, the
   * caller refreshes the comparison). False when nothing was installed.
   */
  takeHubVersion(startSnap: unknown, revision: number): Promise<boolean> {
    return this.enqueue(() => this.install(startSnap, true, revision));
  }

  /** "Pobierz moją wersję": always the editor state at click time (R3b item 2). */
  async downloadBytes(): Promise<ArrayBuffer | null> {
    return (await this.editor?.save()) ?? null;
  }

  /**
   * "Wczytaj wersję z Hubu": over unsaved edits only after an explicit confirmation; it discards only the content
   * shown when the lawyer confirmed (any change after it aborts the reload).
   */
  async reloadFromHub(): Promise<boolean> {
    if ((this.dirty() || this.conflict) && !this.confirm(RELOAD_CONFIRM_MESSAGE(this.revision))) return false;
    const confirmedSnap = this.live();
    return this.enqueue(() => this.install(confirmedSnap, true));
  }

  /** Something the hub does not hold yet: a content difference, a save in flight, a conflict, or a pending status. */
  hasUnsaved(): boolean {
    return this.dirty() || !!this.saving || !!this.conflict || this.status !== 'saved';
  }

  /**
   * Before the window is left (R3f item B): pending edits are saved and the hub's answer is awaited. Resolves true only
   * when nothing is pending afterwards; false on a refusal, a conflict, an error or after `timeoutMs`.
   */
  async leave(timeoutMs = LEAVE_TIMEOUT_MS): Promise<boolean> {
    if (this.timer !== null) this.timers.clear(this.timer);
    this.timer = null;
    let timer: unknown = null;
    const timedOut = new Promise<false>((resolve) => { timer = this.timers.set(() => resolve(false), timeoutMs); });
    try {
      const saved = this.save().then(() => !this.hasUnsaved(), () => false);
      return await Promise.race([saved, timedOut]);
    } finally {
      this.timers.clear(timer);
    }
  }

  /**
   * Cancels any scheduled debounced autosave (and awaits an already-in-flight save) so an explicit
   * "Zignoruj i zapisz jako kopię" recovery action is not immediately followed by a stale 422 autosave
   * that resurrects the external-change banner.
   */
  async cancelPendingAutosave(): Promise<void> {
    if (this.timer !== null) {
      this.timers.clear(this.timer);
      this.timer = null;
    }
    if (this.saving) {
      await this.saving.catch(() => undefined);
    }
    if (this.timer !== null) {
      this.timers.clear(this.timer);
      this.timer = null;
    }
    const live = this.live();
    if (live !== null && live !== undefined) {
      this.suppressedSnap = live;
    }
  }

  dispose(): void {
    if (this.timer !== null) this.timers.clear(this.timer);
    this.timer = null;
  }
}
