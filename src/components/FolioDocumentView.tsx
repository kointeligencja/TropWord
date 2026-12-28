/**
 * R3: the editing window (docs/PLAN-folio.md §1, protocol points 2–7).
 * - folio's DocxEditor in suggesting mode, the lawyer as author; Polish messages through IntlProvider;
 * - accept/reject live only in the LexDocx panel (decision 2): folio's buttons are hidden and the hub refuses a save
 *   that decides a change (plan B).
 * R3b: the save/flush/reload/conflict logic lives in `folio-sync.ts` (tested without a browser); this component only
 * wires folio's editor and the hub client to it.
 * R3d: the guarantee is the content check in `folio-sync.ts` (the ProseMirror document is the snapshot). While hub
 * bytes are installed editing is also turned off (second layer): the editing view is made non-editable, native
 * beforeinput/paste/drop/keydown are refused in the capture phase, and a transparent cover blocks the toolbar and
 * context menu.
 * R3e: headers and footers are read-only in the window (folio's showHeaderFooterEditing=false; owner answer 6: the
 * lawyer does not edit them here), because the content check guards the body only; a visible hint says so. While hub
 * bytes are installed the status line says so, and every keystroke refused in that time is reported visibly.
 * R3f (Sol's review of R3e):
 * - allow-list: only the main body (paragraphs and table cells) is editable. A double-click on anything else (header,
 *   footer, empty header/footer slot, footnote, endnote, page margin) never reaches folio, edits aimed at a non-body
 *   editing surface are refused, and the save path refuses any package that changes a part other than the body
 *   (folio-sync.ts, story-guard.ts);
 * - one choke point (capture listener on the document) sees every input type (keys, beforeinput without a key, IME
 *   commit, paste, cut, drop) in every state where input is refused (initial fetch, load of assistant changes) and
 *   counts it; outside those states it marks the window as having unsaved edits at once;
 * - the window is left (document switch, reload) only after `leave()` saved pending edits and the hub answered;
 * - after a load the caret goes back to its paragraph (paraId) and offset; if that is not possible a notice says so.
 * R3g: from the moment a document switch is committed until it ends, the window is frozen (`freeze`/`unfreeze`): the
 * same choke point refuses and counts input into the old document, and the status line says why.
 * R3n (owner decision D3):
 * - D3a + B1: while an assistant operation is loaded (FolioSync's hold, usually under 1 s) the choke point queues the
 *   lawyer's input instead of refusing it; when the hold ends it is typed at the caret as real input (text as pasted
 *   plain text, Enter/Backspace/Delete/Tab and shortcuts as key events), so it is tracked under the lawyer's name. Only
 *   what cannot be typed back (a drop, a cut, an IME composition, a key the editor ignores, a caret that could not
 *   return) is counted and reported;
 * - D3b: the answer to editor:flush names the caret paragraph (paraId) while the lawyer is active in the window (input
 *   or a click within CARET_IDLE_MS); the hub refuses the assistant's propose_* there;
 * - D3c: on a conflict the lawyer's unsaved paragraph edits are shown next to the hub's new version; one click installs
 *   the new version and types the edits of paragraphs it did not change; the rest stays listed for retyping.
 */
import { flashParagraph } from './para-jump-highlight';
import { polishFolioError } from './folio-errors';
import { forwardRef, memo, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import { Eye, EyeOff, MessageSquare, X } from 'lucide-react';
import { IntlProvider } from 'use-intl';
import { TextSelection } from 'prosemirror-state';
import { DocxEditor, getFolioSelectionViewportRect, type DocxEditorRef } from '@stll/folio-react';
import { FOLIO_SELECT_PL } from './folio-select-pl';
import { folioMessages } from './folio-messages';
import '@stll/folio-react/editor.css';
import { hubClient, type HubWsEvent } from '../api/hub-client';
import type { LawyerInstructionView, WorkMode } from '../core/types';
import { FolioSync, type SyncView } from './folio-sync';
import { CONFLICT_EDITS_TITLE, CONFLICT_LEFTOVER_MESSAGE, conflictEdits, docxParagraphTexts, textDiff, type ConflictEdit } from './conflict-edits';
import { docxDirtyParagraphs } from './dirty-paragraphs';
import { heldTexts, replayHeld, targetOf, withUnplaced, type HeldInput, type HeldItem, type ReplayIo, type ReplayView } from './held-replay';
import {
  buildActiveRevisionStyleCss,
  FOLIO_NON_BODY_SELECTOR,
  sanitizeRevisionIds,
} from './active-revision-style';
import { buildTaskMarkerCss } from './task-marker-style';
import {
  captureBodySelection,
  findPassageRangeInParagraph,
  type CapturedBodySelection,
  type CapturePmNode,
} from './selection-capture';
import {
  computeSelectionPillPosition,
  SelectionTaskOverlay,
  type SelectionPillPosition,
} from './SelectionTaskOverlay';
import { isFolioAppShortcut, shouldIgnoreAssignShortcutElement } from './folio-shortcuts';
import { focusIsFree } from './useModalFocus';

export { isFolioAppShortcut };

import type { FolioSyncBannerState } from './TopBar';
import { msg, t, tm, useLang } from '../i18n';
export type { FolioSyncBannerState };

export { AUTOSAVE_IDLE_MS } from './folio-sync';

const ZOOM_PRESETS = [0.85, 1, 1.15, 1.25] as const;

export interface FolioDocumentViewHandle {
  scrollToParaId(paraId: string): boolean;
  /** Stage 3 #1a: scrolls directly to a body [data-revision-id] when mounted, falling back to scrollToParaId. */
  scrollToAnchor(paraId: string, revisionIds?: number[]): boolean;
  /** Zadania dla Asystenta: scrolls to `paraIdHex` and temporarily highlights the exact quote via Folio's passage highlight overlay (zero PM transaction). */
  highlightPassage(paraIdHex: string, quote: string, prefix?: string, suffix?: string): boolean;
  /** Zadania dla Asystenta: captures the current body/table selection or caret (null when outside body). */
  captureSelection(): CapturedBodySelection | null;
  /** Returns keyboard focus to the Folio body editor (`collapse`: caret after the selected text, so typing never replaces it). */
  focusEditor(options?: { collapse?: boolean }): void;
  /** Saves pending edits and waits for the hub (R3f item B); false: the window must not be left. */
  leave(): Promise<boolean>;
  /** R-WC3: exports the live in-window .docx bytes (including edits not yet accepted by the hub after an external disk change). */
  exportCurrentBytes(): Promise<Uint8Array | null>;
  /** R3g: a document switch is committed: input into this window is refused and counted until `unfreeze`. */
  freeze(): void;
  /** R3g: the switch ended. Returns the inputs refused meanwhile; `report`: show them in this window (it stays). */
  unfreeze(report: boolean): number;
  /**
   * QA P1-3: the window holds something the hub does not: typed content not saved yet, a save in flight, a failed or
   * refused save, a conflict, edits folio has not serialized yet, or held input not typed yet.
   */
  hasUnsavedWindowEdits(): boolean;
  /**
   * QA P1-1: the hub's revision read after a WebSocket reconnect; a newer one is loaded into the page exactly like a
   * `doc:revision` (never over unsaved edits). Resolves true when a load started, false when the page was current.
   */
  syncToRevision(docRevision: number): Promise<boolean>;
  /** Cancels any pending debounced autosave (used before "Zignoruj i zapisz jako kopię"). */
  cancelPendingAutosave(): Promise<void>;
}


interface Props {
  docId: string;
  mode?: WorkMode;
  lawyerAuthor: string;
  outlineOpen?: boolean;
  formattingOpen?: boolean;
  commentCount?: number;
  /** Stage 3 #1a: numeric w:id values for the currently selected body tracked change card. */
  activeRevisionIds?: number[];
  /** Stage 3 #1b: fired when the user clicks a tracked change inside the A4 body page. */
  onSelectRevisionFromPage?(revisionId: number): void;
  onNotice(message: string, kind?: 'info' | 'error'): void;
  /** R3h: the window's input choke point is listening (the app's connecting-screen counter can stop). */
  onInputGuard?(): void;
  /** The document is on the page and takes input. */
  onReady?(docId: string): void;
  /** Reports when Folio's comments sidebar opens/switches surface ('drawer' | 'column') or closes (null). */
  onCommentsSidebarSurfaceChange?(surface: 'drawer' | 'column' | null): void;
  /** Lifts live sync status up to the unified TopBar status slot. */
  onSyncStatusChange?(state: FolioSyncBannerState | null): void;
  /**
   * QA P1-4: the message of the app's red banner above the editor (external change on disk, hub restart) while it is
   * shown. The window's conflict strip then stays (with its buttons) but is not a second red banner with that reason.
   */
  outerAlertMessage?: string | null;
  /**
   * QA R2 NEW-1: true while the hub-session-lost banner is shown (the restarted hub has no open session for this docId).
   * Suppresses the editor's conflict strip so the user never sees a duplicate download button or a dead "Wczytaj wersję
   * z Hubu" button that would 404.
   */
  sessionLost?: boolean;
  /** QA P1-4: the reason the window's conflict strip shows (null: none), so the app's notice never repeats it. */
  onConflictChange?(reason: string | null): void;
  /** Zadania dla Asystenta (1B): active task views for right-margin numbered badges (`#1`, `#2`, `1·2`). */
  lawyerInstructions?: readonly LawyerInstructionView[];
  /** Zadania dla Asystenta (1A): whether to publish live selection to the Hub over WebSocket (default true). */
  shareSelectionWithAssistant?: boolean;
  /** Zadania dla Asystenta: lifts only a boolean flag (when it flips) so App never re-renders on every keystroke or caret move. */
  onHasSelectionChange?(hasSelection: boolean): void;
  /** Zadania dla Asystenta: triggered by Option B floating pill, right-click menu, or ⌘⇧. */
  onRequestAssignTask?(selection: CapturedBodySelection): void;
  /** Zadania dla Asystenta: 1-click "Kopiuj odnośnik dla Asystenta" from floating pill or right-click menu. */
  onCopySelectionReference?(selection: CapturedBodySelection): void;
}

/** The part of folio's ProseMirror view the window uses (the document is immutable: a new object on every change). */
interface PmNode extends CapturePmNode {
  eq(other: PmNode): boolean;
  isTextblock: boolean;
  isText?: boolean;
  text?: string;
  marks?: ReadonlyArray<{ type: { name: string } }>;
  attrs: { paraId?: string | null };
  content: { size: number };
  textBetween(from: number, to: number, blockSeparator?: string, leafText?: string): string;
  descendants(fn: (node: PmNode, pos: number) => boolean | void): void;
  nodesBetween(from: number, to: number, fn: (node: PmNode, pos: number) => boolean | void): void;
}
interface PmView {
  state: {
    doc: PmNode;
    selection: { from: number; to: number; head: number; $head: { depth: number; node(depth: number): PmNode; start(depth: number): number } };
    tr: { setSelection(selection: unknown): unknown };
  };
  editable: boolean;
  dom: HTMLElement;
  setProps(props: { editable?: () => boolean }): void;
  dispatch(tr: unknown): void;
  focus(): void;
  hasFocus(): boolean;
}

const CONTEXT_MENU_ASSIGN_ID = 'tw-assign-assistant-task';
const CONTEXT_MENU_COPY_REF_ID = 'tw-copy-assistant-ref';

const TASK_CONTEXT_MENU_ITEMS = [
  { id: CONTEXT_MENU_ASSIGN_ID, label: msg('Zleć Asystentowi…'), requiresSelection: false },
  { id: CONTEXT_MENU_COPY_REF_ID, label: msg('Kopiuj odnośnik dla Asystenta'), requiresSelection: false },
] as const;

/** R3p B1: held text not typed yet, per document, for this browser tab (survives a document switch and a reload). */
const UNPLACED_KEY = (docId: string) => `lexdocx:unplaced:${docId}`;
function readUnplaced(docId: string): string[] {
  try {
    const value: unknown = JSON.parse(window.sessionStorage.getItem(UNPLACED_KEY(docId)) ?? '[]');
    return Array.isArray(value) ? value.filter((item): item is string => typeof item === 'string') : [];
  } catch {
    return [];
  }
}
function writeUnplaced(docId: string, texts: string[]): void {
  try {
    if (texts.length) window.sessionStorage.setItem(UNPLACED_KEY(docId), JSON.stringify(texts));
    else window.sessionStorage.removeItem(UNPLACED_KEY(docId));
  } catch {
    // storage refused (private window): the window's own list (unplaced) still shows the text
  }
}

/** R3o B2: held input is typed back as the lawyer's input: text as pasted plain text, keys as key events. */
const replayIo = (current: PmView): ReplayIo => ({
  typeText: (_view, text) => {
    const data = new DataTransfer();
    data.setData('text/plain', text);
    current.dom.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
  },
  pressKey: (_view, key) => {
    current.dom.dispatchEvent(new KeyboardEvent('keydown', { ...key, bubbles: true, cancelable: true }));
  },
});

/** R3o S2: keys that move the caret; among held input they cannot be replayed in order, so they are reported. */
const NAVIGATION_KEYS = new Set(['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown']);

/** QA P1-4: the window's conflict strip under the app's red banner (external change, hub restart) that gives the reason. */
export const WINDOW_EDITS_HELD_MESSAGE =
  msg('Poprawki wpisane w tym oknie nie zostały zapisane w Hubie (powód podaje czerwony komunikat wyżej). Zanim przeładujesz albo ponownie otworzysz dokument, pobierz swoją wersję (.docx), żeby ich nie stracić.');

export const UNPLACED_INPUT_MESSAGE =
  msg('Tekstu wpisanego podczas wczytywania zmian Asystenta nie wpisano, bo miejsce, w którym był pisany, zmieniło się albo zniknęło (okno nie wpisuje go nigdzie indziej). Skopiuj go i wpisz ręcznie:');

export const LEFT_DURING_HOLD_MESSAGE = (texts: string[]) =>
  t`Dokument zamknięto lub przełączono, zanim okno wpisało tekst wpisany podczas wczytywania zmian Asystenta. Tego tekstu nie zapisano; skopiuj go i wpisz ponownie: „${texts.join(' / ')}”.`;

export const COMPARISON_CHANGED_MESSAGE =
  msg('Treść okna albo wersja w Hubie zmieniła się po pokazaniu porównania, więc niczego nie przeniesiono. Porównanie odświeżono: sprawdź je i kliknij „Przenieś moje poprawki” ponownie.');

/** R3n D3b: the caret paragraph is reported to the hub only within this time after the lawyer's last input or click. */
export const CARET_IDLE_MS = 60_000;

/** Finds the textblock with this paraId: the node and the position right inside it. */
function paragraphByParaId(view: PmView, paraId: string): { node: PmNode; start: number } | null {
  let found: { node: PmNode; start: number } | null = null;
  view.state.doc.descendants((node, pos) => {
    if (found) return false;
    if (node.isTextblock && node.attrs.paraId === paraId) {
      found = { node, start: pos + 1 };
      return false;
    }
    return true;
  });
  return found;
}

/**
 * R3n D3c: types one moved edit into the paragraph with this paraId, as the lawyer's input (selection, then pasted
 * text or Backspace), only when its text (tracked deletions left out) is still `base`. False when it cannot.
 */
function typeEdit(view: PmView, paraId: string, base: string, mine: string): boolean {
  const para = paragraphByParaId(view, paraId);
  if (!para) return false;
  const { node, start } = para;
  const pieces: Array<{ at: number; text: string }> = [];
  node.descendants((child, pos) => {
    if (child.isText && !(child.marks ?? []).some((mark) => mark.type.name === 'deletion')) pieces.push({ at: start + pos, text: child.text ?? '' });
    return true;
  });
  if (pieces.map((piece) => piece.text).join('') !== base) return false;
  const position = (offset: number) => {
    let seen = 0;
    for (const piece of pieces) {
      const end = seen + piece.text.length;
      if (offset <= end) return piece.at + (offset - seen);
      seen = end;
    }
    return pieces.length ? pieces[pieces.length - 1].at + pieces[pieces.length - 1].text.length : start;
  };
  const diff = textDiff(base, mine);
  const from = position(diff.from);
  const to = diff.to === diff.from ? from : position(diff.to);
  try {
    view.focus();
    view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc as never, from, to)));
    if (diff.insert) {
      const data = new DataTransfer();
      data.setData('text/plain', diff.insert);
      view.dom.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
    } else if (to > from) {
      view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'Backspace', code: 'Backspace', keyCode: 8, bubbles: true, cancelable: true }));
    }
  } catch {
    return false;
  }
  // R3o S4: the paragraph must now read as the lawyer's version (tracked deletions left out), else it is reported.
  const after = paragraphByParaId(view, paraId);
  if (!after) return false;
  let text = '';
  after.node.descendants((child) => {
    if (child.isText && !(child.marks ?? []).some((mark) => mark.type.name === 'deletion')) text += child.text ?? '';
    return true;
  });
  return text === mine;
}

/** Native events seen by the single input choke point (capture phase, before folio sees them). */
const INPUT_EVENTS = ['beforeinput', 'keydown', 'keyup', 'keypress', 'paste', 'cut', 'drop', 'dragover', 'compositionstart', 'compositionend', 'contextmenu'] as const;
/** Refused (not counted) while input is refused: they start no edit of their own. */
const REFUSE_ONLY = new Set(['keyup', 'keypress', 'dragover', 'compositionstart', 'contextmenu']);
const CLICK_EVENTS = ['mousedown', 'mouseup', 'click', 'dblclick'] as const;

/** R3f allow-list: what is not the main body of the document (read-only in the window). */
const NON_BODY = FOLIO_NON_BODY_SELECTOR;
const isNonBody = (target: Element) => !!target.closest(NON_BODY) || (!!target.closest('.layout-page') && !target.closest('.layout-page-content'));

/** Where the caret is: its paragraph (paraId), the offset in it and the text before it. */
interface Caret { paraId: string; offset: number; prefix: string }

function caretOf(view: PmView): Caret | null {
  const { selection } = view.state;
  const $head = selection.$head;
  for (let depth = $head.depth; depth > 0; depth--) {
    const node = $head.node(depth);
    if (node.isTextblock && node.attrs.paraId) {
      const offset = selection.head - $head.start(depth);
      return { paraId: node.attrs.paraId, offset, prefix: node.textBetween(0, offset, '\n', ' ') };
    }
  }
  return null;
}

/** Puts the caret back; false when its paragraph is gone or the text before the caret changed. */
function restoreCaret(view: PmView, caret: Caret): boolean {
  let start = -1;
  let para: PmNode | null = null;
  view.state.doc.descendants((node, pos) => {
    if (para) return false;
    if (node.isTextblock && node.attrs.paraId === caret.paraId) {
      para = node;
      start = pos + 1;
      return false;
    }
    return true;
  });
  const found = para as PmNode | null;
  if (!found || caret.offset > found.content.size || found.textBetween(0, caret.offset, '\n', ' ') !== caret.prefix) return false;
  try {
    view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc as never, start + caret.offset)));
    view.focus();
    return true;
  } catch {
    return false;
  }
}

export const CARET_MOVED_MESSAGE = msg('Po wczytaniu zmian Asystenta kursor nie mógł wrócić na swoje miejsce (akapit, w którym był, zmienił się albo zniknął). Kliknij w tekst w miejscu, w którym chcesz pisać.');

export const DROPPED_INPUT_MESSAGE = (count: number) =>
  t`Nie przyjęto znaków wpisanych podczas wczytywania dokumentu lub zmian Asystenta (liczba odrzuconych naciśnięć klawiszy, wpisanych tekstów, wklejeń lub upuszczeń: ${count}). Sprawdź tekst i wpisz je ponownie.`;

export const HOLDING_MESSAGE = msg('Wczytywanie zmian Asystenta… To, co teraz wpiszesz, pojawi się w tekście zaraz po wczytaniu.');

export const READ_ONLY_HINT = msg('Edycja: treść główna i tabele; nagłówki, stopki i przypisy tylko do odczytu.');

/**
 * R3i item 2: folio's "Lista punktowana" is hidden. folio counts a list level with w:numFmt="none" as a bullet level
 * (isBulletLevel in @stll/folio-core docx/numberingParser.js), so in documents whose numbering already has such a
 * list (LibreOffice's outline list, e.g. all synthetic fixtures) the button reuses it: the window shows a bullet
 * list, the saved paragraph has no bullet (docs/review/runda-r3.md, R3i). Numbered lists are not affected.
 */
export const BULLET_HINT = msg('Zamiast punktorów użyj listy numerowanej.');

/**
 * R3i item 2: the caret is collapsed in a body paragraph whose text before it (deleted text left out) is exactly "-"
 * or "*", i.e. the space typed next would start folio's bullet list autoformat.
 */
function bulletMarkerBeforeCaret(surface: Element): boolean {
  const selection = window.getSelection();
  if (!selection || !selection.isCollapsed || !selection.anchorNode || !surface.contains(selection.anchorNode)) return false;
  const anchor = selection.anchorNode instanceof Element ? selection.anchorNode : selection.anchorNode.parentElement;
  const paragraph = anchor?.closest('p');
  if (!paragraph || !surface.contains(paragraph)) return false;
  const range = document.createRange();
  range.setStart(paragraph, 0);
  range.setEnd(selection.anchorNode, selection.anchorOffset);
  const before = range.cloneContents();
  before.querySelectorAll('del, [class*="delet"], [data-deletion], [contenteditable="false"]').forEach((node) => node.remove());
  return /^[-*]$/.test((before.textContent ?? '').replace(/​/g, ''));
}

const sameDoc = (a: unknown, b: unknown) => a === b || (!!a && !!b && (a as PmNode).eq(b as PmNode));

const nextFrame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));

const FolioDocumentViewInner = forwardRef<FolioDocumentViewHandle, Props>(function FolioDocumentView(
  {
    docId,
    mode = 'review',
    lawyerAuthor,
    outlineOpen = false,
    formattingOpen = false,
    commentCount = 0,
    activeRevisionIds,
    onSelectRevisionFromPage,
    onNotice,
    onInputGuard, onReady,
    onCommentsSidebarSurfaceChange,
    onSyncStatusChange,
    outerAlertMessage = null,
    sessionLost = false,
    onConflictChange,
    lawyerInstructions,
    shareSelectionWithAssistant = true,
    onHasSelectionChange,
    onRequestAssignTask,
    onCopySelectionReference,
  },
  handle,
) {
  const lang = useLang();
  // A new array only on a language change: folio gets it as a prop.
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const contextMenuItems = useMemo(() => TASK_CONTEXT_MENU_ITEMS.map((item) => ({ ...item, label: t(item.label) })), [lang]);
  const editorRef = useRef<DocxEditorRef>(null);
  const pmView = useRef<PmView | null>(null);
  const folioContainerRef = useRef<HTMLDivElement>(null);
  const wrapper = useRef<HTMLDivElement>(null);
  const zoomMenuRef = useRef<HTMLDivElement>(null);
  const [pillPos, setPillPos] = useState<SelectionPillPosition | null>(null);
  const latestSelectionRef = useRef<CapturedBodySelection | null>(null);
  const lastHasSelectionRef = useRef(false);
  const selectionPublishTimerRef = useRef<number | null>(null);
  const pillTimerRef = useRef<number | null>(null);
  /** The selected text still offers the task button; it hides while scrolling and then returns next to the text. */
  const pillOfferedRef = useRef(false);
  const pillRafRef = useRef<number | null>(null);
  const passageHighlightTimerRef = useRef<number | null>(null);
  const shareSelectionRef = useRef(shareSelectionWithAssistant);
  shareSelectionRef.current = shareSelectionWithAssistant;
  const onHasSelectionChangeRef = useRef(onHasSelectionChange);
  onHasSelectionChangeRef.current = onHasSelectionChange;
  const reportHasSelection = useCallback((next: boolean) => {
    if (lastHasSelectionRef.current === next) return;
    lastHasSelectionRef.current = next;
    onHasSelectionChangeRef.current?.(next);
  }, []);
  const onRequestAssignTaskRef = useRef(onRequestAssignTask);
  onRequestAssignTaskRef.current = onRequestAssignTask;
  const onCopySelectionReferenceRef = useRef(onCopySelectionReference);
  onCopySelectionReferenceRef.current = onCopySelectionReference;
  /** Input is refused from the start (initial fetch) until the editor is attached, and while hub bytes load. */
  const inputBlocked = useRef(true);
  const [caretMoved, setCaretMoved] = useState(false);
  const [readOnlyTouched, setReadOnlyTouched] = useState(false);
  const [installing, setInstalling] = useState(false);
  const [commentsSidebarOpen, setCommentsSidebarOpen] = useState(false);
  const [markupView, setMarkupView] = useState<'all-markup' | 'final'>('all-markup');
  const [zoom, setZoom] = useState(1);
  const manualZoomRef = useRef(false);
  const [zoomMenuOpen, setZoomMenuOpen] = useState(false);
  /** R3g: a document switch is in progress (input refused, counted, reported by whoever ends the switch). */
  const frozen = useRef(false);
  const [switching, setSwitching] = useState(false);
  /** Keystrokes, pastes and drops refused while hub bytes were installed (R3e: never silently). */
  const droppedInput = useRef(0);
  const [dropped, setDropped] = useState(0);
  const scrollTop = useRef(0);
  const [initial, setInitial] = useState<ArrayBuffer | null>(null);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [view, setView] = useState<SyncView>({ status: 'saved', conflict: null, revision: 0 });
  const onInputGuardRef = useRef(onInputGuard);
  onInputGuardRef.current = onInputGuard;
  const onReadyRef = useRef(onReady);
  const focusWhenReady = useRef(false);
  onReadyRef.current = onReady;
  const onCommentsSurfaceRef = useRef(onCommentsSidebarSurfaceChange);
  onCommentsSurfaceRef.current = onCommentsSidebarSurfaceChange;
  const onSyncStatusChangeRef = useRef(onSyncStatusChange);
  onSyncStatusChangeRef.current = onSyncStatusChange;
  const onSelectRevisionFromPageRef = useRef(onSelectRevisionFromPage);
  onSelectRevisionFromPageRef.current = onSelectRevisionFromPage;
  const noticeRef = useRef(onNotice);
  noticeRef.current = onNotice;
  const onConflictChangeRef = useRef(onConflictChange);
  onConflictChangeRef.current = onConflictChange;
  const activeRevisionCss = useMemo(() => buildActiveRevisionStyleCss(activeRevisionIds), [activeRevisionIds]);
  const taskMarkerCss = useMemo(() => buildTaskMarkerCss(lawyerInstructions), [lawyerInstructions]);

  const hideSelectionPill = useCallback(() => {
    pillOfferedRef.current = false;
    if (pillTimerRef.current !== null) {
      window.clearTimeout(pillTimerRef.current);
      pillTimerRef.current = null;
    }
    if (pillRafRef.current !== null) {
      window.cancelAnimationFrame(pillRafRef.current);
      pillRafRef.current = null;
    }
    setPillPos(null);
  }, []);

  const captureLiveSelection = useCallback((): CapturedBodySelection | null => {
    const activeEl = document.activeElement instanceof Element ? document.activeElement : null;
    if (activeEl && isNonBody(activeEl)) return null;
    const current = (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;
    if (!current) return null;
    const { from, to } = current.state.selection;
    return captureBodySelection(current.state.doc, from, to);
  }, []);

  // When the user disables selection sharing in McpConnectModal, immediately clear the hub's 1A RAM selection.
  useEffect(() => {
    if (!shareSelectionWithAssistant) {
      if (selectionPublishTimerRef.current !== null) {
        window.clearTimeout(selectionPublishTimerRef.current);
        selectionPublishTimerRef.current = null;
      }
      hubClient.sendSelection(docId, null);
    }
  }, [docId, shareSelectionWithAssistant]);

  // Clear timers & passage highlight on unmount or docId change.
  useEffect(() => () => {
    if (selectionPublishTimerRef.current !== null) window.clearTimeout(selectionPublishTimerRef.current);
    if (pillTimerRef.current !== null) window.clearTimeout(pillTimerRef.current);
    if (pillRafRef.current !== null) window.cancelAnimationFrame(pillRafRef.current);
    if (passageHighlightTimerRef.current !== null) window.clearTimeout(passageHighlightTimerRef.current);
    hubClient.sendSelection(docId, null);
  }, [docId]);

  const scheduleSelectionPill = useCallback(() => {
    hideSelectionPill();
    pillOfferedRef.current = true;
    pillTimerRef.current = window.setTimeout(() => {
      pillTimerRef.current = null;
      let attempts = 0;
      const measure = () => {
        const current = (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;
        const container = folioContainerRef.current;
        if (!current || !container) {
          setPillPos(null);
          return;
        }
        const { from, to } = current.state.selection;
        if (from === to) {
          setPillPos(null);
          return;
        }
        const rect = getFolioSelectionViewportRect(current as never);
        if (!rect) {
          if (attempts < 2) {
            attempts += 1;
            pillRafRef.current = window.requestAnimationFrame(measure);
          } else {
            setPillPos(null);
          }
          return;
        }
        setPillPos(computeSelectionPillPosition(rect, container.getBoundingClientRect()));
      };
      measure();
    }, 120);
  }, [hideSelectionPill]);

  const handleSelectionTextChange = useCallback(
    (sel: { from: number; to: number; text: string }) => {
      const current = (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;
      const activeEl = document.activeElement instanceof Element ? document.activeElement : null;
      if (!current || (activeEl && isNonBody(activeEl))) {
        latestSelectionRef.current = null;
        reportHasSelection(false);
        hideSelectionPill();
        if (shareSelectionRef.current) hubClient.sendSelection(docId, null);
        return;
      }

      const captured = captureBodySelection(current.state.doc, sel.from, sel.to);
      latestSelectionRef.current = captured;
      reportHasSelection(Boolean(captured));

      if (captured && captured.kind === 'range' && captured.quote.trim().length > 0) {
        scheduleSelectionPill();
      } else {
        hideSelectionPill();
      }

      if (selectionPublishTimerRef.current !== null) {
        window.clearTimeout(selectionPublishTimerRef.current);
      }
      if (!shareSelectionRef.current) return;
      selectionPublishTimerRef.current = window.setTimeout(() => {
        selectionPublishTimerRef.current = null;
        if (!shareSelectionRef.current) return;
        const latest = latestSelectionRef.current;
        if (!latest) {
          hubClient.sendSelection(docId, null);
          return;
        }
        hubClient.sendSelection(docId, {
          ...latest,
          docRevision: syncRef.current.currentRevision(),
          ...(syncRef.current.hasUnsaved() || Boolean(editorRef.current?.hasPendingChanges())
            ? { windowHasUnsavedEdits: true }
            : {}),
        });
      }, 180);
    },
    [docId, hideSelectionPill, reportHasSelection, scheduleSelectionPill],
  );

  // Auto-hide Option B pill on keydown (ignoring bare modifier keys & Mod+C) or contextmenu, and handle ⌘⇧. (`code === 'Period'`) in capture phase.
  useEffect(() => {
    const isModifierOnlyKey = (key: string) =>
      key === 'Meta' || key === 'Control' || key === 'Shift' || key === 'Alt' || key === 'AltGraph';
    const onCaptureKeyDown = (event: KeyboardEvent) => {
      const target = event.target instanceof Element ? event.target : null;
      const mod = event.metaKey || event.ctrlKey;
      const isAssignShortcut =
        mod && event.shiftKey && !event.altKey && (event.code === 'Period' || event.key === '.' || event.key === '>');
      if (isAssignShortcut) {
        if (document.querySelector('[role="dialog"], [aria-modal="true"]')) return;
        const activeEl = document.activeElement instanceof Element ? document.activeElement : null;
        const focusEl = activeEl ?? target;
        if (focusEl && isNonBody(focusEl)) return;
        if (focusEl?.closest?.('[data-tw-task-ui]')) return;
        if (
          shouldIgnoreAssignShortcutElement(
            focusEl as HTMLElement | null,
            Boolean(focusEl && wrapper.current?.contains(focusEl)),
          )
        ) {
          return;
        }
        const captured = captureLiveSelection() ?? latestSelectionRef.current;
        if (captured) {
          event.preventDefault();
          event.stopImmediatePropagation();
          hideSelectionPill();
          onRequestAssignTaskRef.current?.(captured);
        }
        return;
      }
      if (isModifierOnlyKey(event.key)) return;
      if (mod && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 'c') return;
      if (!target?.closest?.('[data-tw-task-ui]')) {
        hideSelectionPill();
      }
    };
    const onCaptureContextMenu = (event: MouseEvent) => {
      const target = event.target instanceof Element ? event.target : null;
      if (target && wrapper.current?.contains(target)) {
        hideSelectionPill();
      }
    };
    document.addEventListener('keydown', onCaptureKeyDown, true);
    document.addEventListener('contextmenu', onCaptureContextMenu, true);
    return () => {
      document.removeEventListener('keydown', onCaptureKeyDown, true);
      document.removeEventListener('contextmenu', onCaptureContextMenu, true);
    };
  }, [captureLiveSelection, hideSelectionPill]);

  const handleCustomContextAction = useCallback(
    (actionId: string, selectionRange: { from: number; to: number }) => {
      hideSelectionPill();
      const current = (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;
      if (!current) return;
      const captured =
        captureBodySelection(current.state.doc, selectionRange.from, selectionRange.to) ??
        captureLiveSelection() ??
        latestSelectionRef.current;
      if (!captured) return;
      latestSelectionRef.current = captured;
      reportHasSelection(Boolean(captured));
      if (actionId === CONTEXT_MENU_ASSIGN_ID) {
        onRequestAssignTaskRef.current?.(captured);
      } else if (actionId === CONTEXT_MENU_COPY_REF_ID) {
        onCopySelectionReferenceRef.current?.(captured);
      }
    },
    [captureLiveSelection, hideSelectionPill, reportHasSelection],
  );

  // Stage 3 #1b: capture-phase click on any body [data-revision-id] selects the matching card in InspectorPanel
  // without interfering with Folio's native caret/focus behavior.
  useEffect(() => {
    const root = wrapper.current;
    if (!root) return;
    const onCaptureClick = (event: MouseEvent) => {
      const target = event.target instanceof Element ? event.target : null;
      if (!target) return;
      const revEl = target.closest('[data-revision-id]');
      if (!revEl || !root.contains(revEl) || isNonBody(revEl)) return;
      const raw = revEl.getAttribute('data-revision-id');
      if (!raw || !/^\d+$/.test(raw)) return;
      const revId = Number(raw);
      if (!Number.isSafeInteger(revId)) return;
      onSelectRevisionFromPageRef.current?.(revId);
    };
    root.addEventListener('click', onCaptureClick, true);
    return () => root.removeEventListener('click', onCaptureClick, true);
  }, [initial]);

  // Lift live sync status up to TopBar once initial document bytes are mounted.
  useEffect(() => {
    if (!initial) {
      onSyncStatusChangeRef.current?.(null);
      return;
    }
    onSyncStatusChangeRef.current?.({
      status: view.status,
      holding: Boolean(view.holding),
      installing,
      switching,
    });
  }, [initial, view.status, view.holding, installing, switching]);

  useEffect(() => () => {
    onSyncStatusChangeRef.current?.(null);
  }, []);

  // QA P1-4: the app needs the reason shown in the conflict strip, so its notice banner never repeats it.
  const shownConflictReason = view.conflict?.reason ?? null;
  useEffect(() => {
    onConflictChangeRef.current?.(shownConflictReason);
  }, [shownConflictReason]);
  useEffect(() => () => {
    onConflictChangeRef.current?.(null);
  }, []);

  // Keep collapsed Folio toolbar non-focusable (`inert` + `aria-hidden`) while preserving DOM mount for comments proxy.
  useEffect(() => {
    if (!initial) return;
    const applyToolbarSemantics = () => {
      const toolbar = wrapper.current?.querySelector<HTMLElement>('[data-folio-toolbar="true"]');
      const target = toolbar?.parentElement ?? toolbar;
      if (!target) return;
      target.setAttribute('aria-hidden', formattingOpen ? 'false' : 'true');
      target.inert = !formattingOpen;
    };
    applyToolbarSemantics();
    const frame = window.requestAnimationFrame(applyToolbarSemantics);
    return () => window.cancelAnimationFrame(frame);
  }, [formattingOpen, initial]);

  useEffect(() => {
    if (!zoomMenuOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      if (zoomMenuRef.current && !zoomMenuRef.current.contains(event.target as Node)) {
        setZoomMenuOpen(false);
      }
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        setZoomMenuOpen(false);
      }
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [zoomMenuOpen]);

  const handleToggleFolioComments = () => {
    const root = wrapper.current;
    if (!root) return;
    const toolbar = root.querySelector<HTMLElement>('[data-folio-toolbar="true"]');
    const target = toolbar?.parentElement ?? toolbar;
    const btn = root.querySelector<HTMLButtonElement>('[data-testid="toolbar-comments-toggle"]');
    if (!btn) return;
    const wasInert = Boolean(target?.inert);
    if (target && wasInert) target.inert = false;
    btn.click();
    if (target && wasInert) target.inert = true;
  };

  const computeAutoFitZoom = useCallback((): number => {
    const root = wrapper.current;
    if (!root) return 1;
    const width = root.clientWidth;
    if (width <= 0) return 1;
    const outlineWidth = outlineOpen ? 220 : 0;
    const commentsWidth = commentsSidebarOpen ? 288 : 0;
    const available = width - outlineWidth - commentsWidth;
    if (available >= 836) return 1;
    const raw = (available - 36) / 794;
    return Math.max(0.4, Math.min(1, Math.floor(raw * 20) / 20));
  }, [outlineOpen, commentsSidebarOpen]);

  const applyAutoFitZoom = useCallback(() => {
    if (manualZoomRef.current || !editorRef.current) return;
    const targetZoom = computeAutoFitZoom();
    const current = editorRef.current.getZoom();
    if (typeof current === 'number' && Math.abs(current - targetZoom) < 0.01) {
      setZoom(targetZoom);
      return;
    }
    editorRef.current.setZoom(targetZoom);
    const actual = editorRef.current.getZoom();
    setZoom(typeof actual === 'number' && Number.isFinite(actual) ? actual : targetZoom);
  }, [computeAutoFitZoom]);

  useEffect(() => {
    if (!initial) return;
    applyAutoFitZoom();
    const root = wrapper.current;
    if (!root || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => applyAutoFitZoom());
    ro.observe(root);
    return () => ro.disconnect();
  }, [initial, applyAutoFitZoom]);

  const handleSelectZoom = (nextZoom: number) => {
    manualZoomRef.current = true;
    editorRef.current?.setZoom(nextZoom);
    const actual = editorRef.current?.getZoom();
    setZoom(typeof actual === 'number' && Number.isFinite(actual) ? actual : nextZoom);
    setZoomMenuOpen(false);
  };

  const bodyView = () => (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;

  /**
   * Owner rule 2026-12-24: every action leaves the cursor where it is needed next. Closing Folio's own Find panel or
   * sending a new comment in the margin removes the field that had the keyboard; if nothing else took it, the caret
   * goes back to the contract (never over a modal window or another focused field).
   */
  const refocusAfterPanelCloses = () => {
    let frames = 0;
    const attempt = () => {
      if (document.querySelector('[aria-modal="true"]')) return;
      if (wrapper.current?.querySelector('.docx-find-replace-dialog')) return;
      if (!focusIsFree()) {
        // The comment field is removed a frame after the comment appears: wait for it to go, never take a live field.
        const active = document.activeElement;
        if (active && active.closest('.docx-comments-sidebar') && frames++ < 30) window.requestAnimationFrame(attempt);
        return;
      }
      const viewInstance = (editorRef.current?.getEditorRef()?.getView() as unknown as { focus?: () => void } | null | undefined) ?? pmView.current;
      if (typeof viewInstance?.focus === 'function') {
        viewInstance.focus();
        return;
      }
      focusWhenReady.current = true;
      editorRef.current?.ensureEditorView({ focus: false });
    };
    window.requestAnimationFrame(attempt);
  };

  useEffect(() => {
    const root = wrapper.current;
    if (!root || typeof MutationObserver === 'undefined') return;
    let last: 'drawer' | 'column' | null = null;
    let findWasOpen = Boolean(root.querySelector('.docx-find-replace-dialog'));
    const readSurface = (): 'drawer' | 'column' | null => {
      const aside = root.querySelector('.docx-comments-sidebar');
      if (!aside) return null;
      const surface = aside.getAttribute('data-folio-comments-surface');
      return surface === 'drawer' ? 'drawer' : 'column';
    };
    const emitIfChanged = () => {
      const next = readSurface();
      if (next !== last) {
        last = next;
        setCommentsSidebarOpen(next !== null);
        onCommentsSurfaceRef.current?.(next);
      }
      const findOpen = Boolean(root.querySelector('.docx-find-replace-dialog'));
      if (findWasOpen && !findOpen) refocusAfterPanelCloses();
      findWasOpen = findOpen;
    };
    emitIfChanged();
    const observer = new MutationObserver(emitIfChanged);
    observer.observe(root, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['data-folio-comments-surface'],
    });
    return () => {
      observer.disconnect();
      if (last !== null) {
        last = null;
        setCommentsSidebarOpen(false);
        onCommentsSurfaceRef.current?.(null);
      }
    };
  }, [initial]);

  // Sending a comment or reply from the margin removes its field: once it is gone, the caret goes back to the text.
  useEffect(() => {
    const root = wrapper.current;
    if (!root) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.isComposing || !(event.key === 'Escape' || (event.key === 'Enter' && !event.shiftKey))) return;
      const target = event.target;
      if (target instanceof HTMLTextAreaElement && target.closest('.docx-comments-sidebar')) refocusAfterPanelCloses();
    };
    const onClick = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Element && target.closest('.docx-comments-sidebar button')) refocusAfterPanelCloses();
    };
    root.addEventListener('keydown', onKeyDown, true);
    root.addEventListener('click', onClick, true);
    return () => {
      root.removeEventListener('keydown', onKeyDown, true);
      root.removeEventListener('click', onClick, true);
    };
  }, [initial]);
  /** R3n D3a: input held during an assistant operation, typed when the hold ends (R3o B2: with where it was typed). */
  const held = useRef<HeldItem[]>([]);
  /** R3o B2: held text that could not be typed where it was typed (shown for copying, never typed elsewhere). */
  const [unplaced, setUnplaced] = useState<string[]>(() => readUnplaced(docId));
  const unplacedRef = useRef(unplaced);
  unplacedRef.current = unplaced;
  /**
   * R3p B1: held text that was not typed is kept per document in sessionStorage until the lawyer dismisses it, so a
   * document switch or a reload of the tab does not lose it: the panel shows it again when the document is opened.
   */
  const keepUnplaced = (texts: string[], report: boolean) => {
    if (texts.length === 0) return;
    // R3p-B1b: the list in this window is kept first; storage only mirrors it (it may refuse to store).
    const next = withUnplaced(unplacedRef.current, readUnplaced(docId), texts);
    unplacedRef.current = next;
    setUnplaced(next);
    writeUnplaced(docId, next);
    if (report) noticeRef.current(LEFT_DURING_HOLD_MESSAGE(texts), 'error');
  };
  const dismissUnplaced = () => {
    writeUnplaced(docId, []);
    setUnplaced([]);
  };
  /** R3o B4: the content the shown comparison was made from. */
  const compared = useRef<unknown>(null);
  /** R3p B4: the hub revision the shown comparison was made against (the only one "move my edits" installs). */
  const comparedRevision = useRef(0);
  /** R3n D3b: time of the lawyer's last input or click in the window. */
  const lastActivity = useRef(0);
  /** R3n D3c: the lawyer's unsaved edits next to the hub's version (shown on a conflict, and what was not moved). */
  const [edits, setEdits] = useState<{ list: ConflictEdit[]; moved: number | null } | null>(null);
  /** R3n D3b: the caret paragraph while the lawyer is active in the window (focused, input or click recently). */
  const activeCaretParaId = (): string | null => {
    const current = bodyView();
    // R3o S3: a background tab or another window in front is not active, although its editor keeps the focus.
    if (!current || document.visibilityState !== 'visible' || !document.hasFocus() || !current.hasFocus()
      || Date.now() - lastActivity.current > CARET_IDLE_MS) return null;
    return caretOf(current)?.paraId ?? null;
  };
  const caretRef = useRef(activeCaretParaId);
  caretRef.current = activeCaretParaId;

  const sync = useMemo(() => new FolioSync(
    {
      getWorkingCopy: () => hubClient.getWorkingCopy(docId),
      editorSave: (base, bytes) => hubClient.editorSave(docId, base, bytes),
      ack: (flushId, pending) => hubClient.acknowledgeFlush(docId, flushId, pending, caretRef.current()),
    },
    { set: (fn, ms) => window.setTimeout(fn, ms), clear: (h) => window.clearTimeout(h as number) },
    // QA P1-4: the conflict is shown once, in the window's own conflict strip (with its buttons);
    // it is no longer pushed to the app's notice banner as well (that was a second red banner with the same text).
    (next) => setView(next),
    (message) => window.confirm(message),
    undefined,
    undefined,
    lawyerAuthor,
  ), [docId]);

  const syncRef = useRef(sync);
  syncRef.current = sync;
  useEffect(() => {
    sync.setLawyer(lawyerAuthor);
  }, [sync, lawyerAuthor]);

  // QA R3 P1: preload folio's dynamic save modules while the hub is reachable. Otherwise, if the hub stops before the
  // lawyer's first edit, the browser permanently caches a failed dynamic import() and breaks offline/restart downloads.
  useEffect(() => {
    void Promise.all([
      import('@stll/folio-core/docx/canonicalSave'),
      import('@stll/folio-core/docx/selectiveSave'),
      import('@stll/folio-core/docx/selectiveSaveTripwire'),
      import('@stll/folio-core/docx/rezip'),
    ]).catch(() => undefined);
  }, []);
  // QA R4 F3: folio cannot hold a tab character typed as text, so a plain-text paste with tabs used to fail with an
  // English error and paste nothing. Such a paste is handed to folio again with each tab as a space, and the lawyer is told.
  useEffect(() => {
    const onPaste = (event: ClipboardEvent) => {
      const target = event.target instanceof Element ? event.target : null;
      if (!target?.closest('.ProseMirror') || !wrapper.current?.contains(target)) return;
      // Only where a paste really goes in (not while input is refused, not into a header, footer or note).
      if (inputBlocked.current || frozen.current || isNonBody(target)) return;
      const data = event.clipboardData;
      if (!data || data.types.includes('text/html')) return;
      const text = data.getData('text/plain');
      if (!text.includes('\t')) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const replaced = new DataTransfer();
      replaced.setData('text/plain', text.replace(/\t/g, ' '));
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: replaced, bubbles: true, cancelable: true }));
      noticeRef.current(t('Wklejony tekst zawierał tabulatory; zamieniono je na spacje (edytor nie zapisuje tabulatora wklejonego jako tekst).'));
    };
    window.addEventListener('paste', onPaste, true);
    return () => window.removeEventListener('paste', onPaste, true);
  }, []);

  /** R3o B1/B2: types the held input (set up with the editor); `leaving`: whatever cannot be typed now is reported. */
  const replayRef = useRef<(leaving?: boolean) => void>(() => undefined);

  useImperativeHandle(handle, () => {
    const scrollToParaIdProtected = (paraId: string): boolean => {
      if (!paraId) return false;
      const prevActive = document.activeElement instanceof HTMLElement ? document.activeElement : null;
      const keepOutsideEditor = !prevActive?.closest?.('.ProseMirror');
      const ok = editorRef.current?.scrollToParaId(paraId) ?? false;
      if (ok && keepOutsideEditor) {
        // Folio's scrollToParaId focuses the hidden ProseMirror in a requestAnimationFrame callback.
        // Queue our rAF strictly after it so keyboard review stays outside the document unless the user focused it.
        // Note: calling .focus() on document.body (or any non-focusable element) is a no-op and leaves focus in
        // .ProseMirror, so always blur .ProseMirror if focus did not leave it.
        const restoreOutsideEditor = () => {
          if (!document.activeElement?.closest?.('.ProseMirror')) return;
          if (
            prevActive &&
            prevActive !== document.body &&
            prevActive !== document.documentElement &&
            prevActive.isConnected &&
            !prevActive.closest('.ProseMirror')
          ) {
            prevActive.focus({ preventScroll: true });
          }
          if (document.activeElement?.closest?.('.ProseMirror')) {
            (document.activeElement as HTMLElement).blur();
          }
        };
        restoreOutsideEditor();
        window.requestAnimationFrame(restoreOutsideEditor);
      }
      if (ok) flashParagraph(wrapper.current, paraId);
      return ok;
    };

    const scrollToAnchor = (paraId: string, revisionIds?: number[]): boolean => {
      const ids = sanitizeRevisionIds(revisionIds);
      const root = wrapper.current;
      if (ids.length > 0 && root) {
        for (const id of ids) {
          const matches = root.querySelectorAll<HTMLElement>(`.layout-page [data-revision-id="${id}"]`);
          for (const el of matches) {
            // QA R4 (real contracts): skip a measuring copy placed far off screen (table cells); the paragraph scroll below finds the visible one.
            const box = el.getBoundingClientRect();
            if (box.right < -1000 || box.width === 0 && box.height === 0) continue;
            if (!isNonBody(el)) {
              el.scrollIntoView({ block: 'center', behavior: 'smooth' });
              // QA R4: with markup shown the jump goes by revision id; flash the paragraph that holds the change.
              const holder = el.closest<HTMLElement>('[data-para-id]')?.getAttribute('data-para-id');
              if (holder || paraId) flashParagraph(root, holder ?? paraId);
              return true;
            }
          }
        }
      }
      return scrollToParaIdProtected(paraId);
    };

    const highlightPassage = (paraIdHex: string, quote: string, prefix?: string, suffix?: string): boolean => {
      const cleanHex = paraIdHex.trim().replace(/^pid_/i, '').toUpperCase();
      if (!cleanHex) return false;
      const scrolled = scrollToParaIdProtected(cleanHex);
      const current = (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;
      if (current) {
        const range = findPassageRangeInParagraph(current.state.doc, cleanHex, quote, prefix, suffix);
        if (range) {
          editorRef.current?.getEditorRef()?.setPassageHighlight(range);
          if (passageHighlightTimerRef.current !== null) window.clearTimeout(passageHighlightTimerRef.current);
          passageHighlightTimerRef.current = window.setTimeout(() => {
            passageHighlightTimerRef.current = null;
            editorRef.current?.clearPassageHighlight();
          }, 3500);
          return true;
        }
      }
      return scrolled;
    };

    return {
      scrollToParaId: scrollToParaIdProtected,
      scrollToAnchor,
      highlightPassage,
      captureSelection: () => captureLiveSelection() ?? latestSelectionRef.current,
      focusEditor: (options) => {
        const body = options?.collapse ? bodyView() : null;
        if (body && body.state.selection.from !== body.state.selection.to) {
          body.dispatch(body.state.tr.setSelection(TextSelection.create(body.state.doc as never, body.state.selection.to)));
        }
        const viewInstance = (editorRef.current?.getEditorRef()?.getView() as unknown as { focus?: () => void } | null | undefined)
          ?? (pmView.current as unknown as { focus?: () => void } | null);
        if (typeof viewInstance?.focus === 'function') {
          viewInstance.focus();
          return;
        }
        // Right after opening, folio has not built its editing view yet: `onEditorViewReady` focuses it.
        focusWhenReady.current = true;
        editorRef.current?.ensureEditorView({ focus: false });
      },
      leave: () => syncRef.current.leave(),
      exportCurrentBytes: async () => {
        const buf = (await syncRef.current.downloadBytes()) ?? (await editorRef.current?.save());
        return buf ? new Uint8Array(buf) : null;
      },
      freeze: () => {
        // R3o B1: a switch during a hold: what was held is typed now if the editor takes input (the switch then saves it
        // before the window is left), the rest is shown to the lawyer, never dropped silently.
        replayRef.current(true);
        frozen.current = true;
        setSwitching(true);
      },
      unfreeze: (report: boolean) => {
        frozen.current = false;
        setSwitching(false);
        const refused = droppedInput.current;
        droppedInput.current = 0;
        if (report && refused > 0) setDropped((count) => count + refused);
        return refused;
      },
      hasUnsavedWindowEdits: () =>
        syncRef.current.hasUnsaved()
        || Boolean(editorRef.current?.hasPendingChanges())
        || held.current.length > 0
        || unplacedRef.current.length > 0,
      syncToRevision: (docRevision: number) => syncRef.current.catchUp(docRevision),
      cancelPendingAutosave: () => syncRef.current.cancelPendingAutosave(),
    };
  }, []);

  useEffect(() => {
    hubClient.watchDocument(docId, { flush: true });
    void sync.initialLoad().then(setInitial).catch((error: unknown) =>
      setLoadError(error instanceof Error ? error.message : t('Nie udało się pobrać kopii roboczej z Hubu.')));
    return () => {
      hubClient.watchDocument(null);
      sync.dispose();
    };
  }, [docId, sync]);

  useEffect(() => {
    if (!initial) return;
    // folio defers its editing view until the first interaction; the content snapshot needs it now.
    editorRef.current?.ensureEditorView({ focus: false });
    // Every view turned off for a load is turned on again (folio may have created a new view meanwhile).
    const disabled = new Set<PmView>();
    const setEditable = (on: boolean) => {
      inputBlocked.current = !on;
      if (!on) {
        const current = bodyView();
        if (current) disabled.add(current);
      } else {
        const current = bodyView();
        if (current) disabled.add(current);
      }
      for (const view of disabled) view.setProps({ editable: () => on });
      if (on) disabled.clear();
      setInstalling(!on);
      if (on && !frozen.current && droppedInput.current > 0) {
        const refused = droppedInput.current; // read now: the state updater runs later
        droppedInput.current = 0;
        setDropped((count) => count + refused);
      }
    };
    sync.attach({
      save: async () => (await editorRef.current?.save()) ?? null,
      snapshot: () => bodyView()?.state.doc ?? null,
      same: sameDoc,
      load: async (bytes) => {
        const top = scrollTop.current;
        const before = bodyView()?.state.doc;
        const hadFocus = !!document.activeElement?.closest?.('.ProseMirror');
        const startView = bodyView();
        const caret = hadFocus && startView ? caretOf(startView) : null;
        setEditable(false);
        let installed = false;
        try {
          await editorRef.current?.loadDocumentBuffer(bytes);
          // folio renders the new document after the load resolves: wait until the view shows it (at most 5 s).
          const started = performance.now();
          while (bodyView()?.state.doc === before && performance.now() - started < 5000) await nextFrame();
          const root = editorRef.current?.getScrollRoot();
          if (root) root.scrollTop = top;
          installed = true;
          return bodyView()?.state.doc ?? null;
        } finally {
          setEditable(true);
          // R3o B1: input held while the install ran is typed now if the hold has already ended.
          if (!syncRef.current.isHolding()) window.setTimeout(() => replayRef.current(), 0);
          // R3f item D: the lawyer was typing: the caret goes back to its paragraph and offset in the (possibly new)
          // editing view. If that is not possible the editor is not focused (keys cannot land elsewhere) and a notice
          // says so.
          if (hadFocus) {
            const view = bodyView();
            const back = installed && !!view && !!caret && restoreCaret(view, caret);
            if (!back) {
              (document.activeElement as HTMLElement | null)?.blur?.();
              setCaretMoved(true);
            }
          }
        }
      },
    });
    // R3n D3a + B1: when the hold ends, the held input is typed at the caret as the lawyer's input. Only what cannot be
    // typed back is counted and reported (never lost silently).
    // R3o: the queue is emptied only when the editor takes input (otherwise it waits for the end of the install, which
    // calls this again); each batch is typed where it was typed (B2); every input must produce an edit, or it is
    // reported (S2); text that cannot be placed is shown for copying, never typed elsewhere.
    const replay = (leaving = false) => {
      if (held.current.length === 0) return;
      const current = bodyView();
      if (!current || inputBlocked.current || frozen.current) {
        if (!leaving) return; // kept: typed after the install
        // R3p B1: kept for this document (shown when the lawyer comes back to it), and reported now.
        keepUnplaced(heldTexts(held.current.splice(0)), true);
        return;
      }
      const items = held.current.splice(0);
      const { lost, refused } = replayHeld(current as unknown as ReplayView, items, replayIo(current));
      if (refused > 0) setDropped((count) => count + refused);
      if (lost.length) keepUnplaced(lost, false);
      sync.onEdit();
    };
    replayRef.current = replay;
    sync.onHeldInput(() => replay());
    // Input accepted from here on; what was refused during the initial fetch is reported now.
    setEditable(true);
    onReadyRef.current?.(docId);
    return () => {
      // R3o B1 / R3p B1: the window closes during a hold: what was held is kept for this document and reported.
      keepUnplaced(heldTexts(held.current.splice(0)), true);
      inputBlocked.current = true;
      replayRef.current = () => undefined;
      sync.onHeldInput(() => undefined);
      sync.attach(null);
    };
  }, [initial, sync]);

  // R3f item C: the single input choke point (capture phase, on the document, before folio's handlers). It sees every
  // input type in every state; while input is refused it refuses and counts, otherwise it marks pending edits at once.
  useEffect(() => {
    let keyCounted = false; // a counted key is followed by its own beforeinput: count once
    const refuse = (event: Event) => {
      // R3h: only the lawyer's input counts (a script's execCommand or synthetic event is not typing).
      if (!event.isTrusted) return;
      const target = event.target instanceof Element ? event.target : null;
      if (target?.closest?.('[data-tw-task-ui]')) return;
      const root = wrapper.current;
      const surface = target?.closest?.('.ProseMirror') ?? null;
      // Aimed at the window, not at the LexDocx panel: the page itself, the window, or an editing surface.
      const aimed = !target || target === document.body || target === document.documentElement
        || (!!root && root.contains(target)) || !!surface;
      if (!aimed) return;
      const key = event instanceof KeyboardEvent ? event.key : '';
      if (event.type === 'keyup') keyCounted = false;
      const composing = event instanceof KeyboardEvent && (event.isComposing || key === 'Process');
      const isAppShortcut = event instanceof KeyboardEvent && isFolioAppShortcut(event);
      let edit = false;
      if (event.type === 'keydown') {
        edit = !composing && !isAppShortcut && (key.length === 1 || key === 'Enter' || key === 'Backspace' || key === 'Delete' || key === 'Tab');
        keyCounted = edit;
      } else if (event.type === 'beforeinput') {
        const input = event as InputEvent;
        edit = !keyCounted && !input.isComposing && input.inputType !== 'insertCompositionText';
        keyCounted = false;
      } else if (event.type === 'compositionend') {
        edit = !!(event as CompositionEvent).data;
      } else if (!REFUSE_ONLY.has(event.type)) {
        edit = true; // paste, cut, drop
      }
      // Allow-list: an edit aimed at a non-body editing surface (a footnote or header editor) is refused.
      const nonBodySurface = !!surface && !!target && isNonBody(target);
      // An editing surface that does not edit (contenteditable=false) ignores input silently: it is reported too.
      const deadSurface = !!surface && surface.getAttribute('contenteditable') === 'false';
      // A key that edits nothing (Escape, an arrow) outside an editing surface belongs to the app (e.g. it closes the
      // document picker during a switch): it is not refused.
      if (!edit && !surface) return;
      if (surface || (!!root && !!target && root.contains(target))) lastActivity.current = Date.now();
      // R3n D3a + B1: during an assistant operation the input is held (typed when the hold ends), not refused.
      if (syncRef.current.isHolding() && !frozen.current && !(!!surface && !!target && isNonBody(target))) {
        const keyboard = event instanceof KeyboardEvent ? event : null;
        const mod = !!keyboard && (keyboard.metaKey || keyboard.ctrlKey);
        // Cmd/Ctrl+V: the paste event that follows is held; Cmd/Ctrl+C copies.
        if (event.type === 'keydown' && mod && ['v', 'c'].includes(key.toLowerCase())) return;
        // R3o S2: a navigation key moves the caret natively while nothing is held; among held input it cannot be
        // replayed in order, so it is refused and reported.
        if (event.type === 'keydown' && NAVIGATION_KEYS.has(key)) {
          if (held.current.length === 0 && !inputBlocked.current) return;
          if (event.cancelable) event.preventDefault();
          event.stopImmediatePropagation();
          setDropped((count) => count + 1);
          return;
        }
        let hold: HeldInput | null = null;
        if (event.type === 'keydown' && edit && keyboard) {
          hold = key.length === 1 && !mod
            ? { text: key }
            : { key: { key, code: keyboard.code, keyCode: keyboard.keyCode, shiftKey: keyboard.shiftKey, altKey: keyboard.altKey, metaKey: keyboard.metaKey, ctrlKey: keyboard.ctrlKey } };
          keyCounted = false;
        } else if (event.type === 'beforeinput' && edit) {
          const input = event as InputEvent;
          if ((input.inputType === 'insertText' || input.inputType === 'insertReplacementText') && input.data) hold = { text: input.data };
          else if (input.inputType === 'insertParagraph') hold = { key: { key: 'Enter', code: 'Enter', keyCode: 13 } };
          else if (input.inputType === 'deleteContentBackward') hold = { key: { key: 'Backspace', code: 'Backspace', keyCode: 8 } };
          else if (input.inputType === 'deleteContentForward') hold = { key: { key: 'Delete', code: 'Delete', keyCode: 46 } };
        } else if (event.type === 'paste') {
          const pasted = (event as ClipboardEvent).clipboardData?.getData('text/plain') ?? '';
          if (pasted) hold = { text: pasted };
        }
        if (hold || !edit) {
          if (event.cancelable) event.preventDefault();
          event.stopImmediatePropagation();
          if (hold) {
            const current = (editorRef.current?.getEditorRef()?.getView() as unknown as PmView | null | undefined) ?? pmView.current;
            held.current.push({ input: hold, at: current ? targetOf(current as unknown as ReplayView) : null });
          }
          return;
        }
      }
      const refusedNow = inputBlocked.current || frozen.current;
      if (refusedNow || nonBodySurface) {
        if (event.cancelable) event.preventDefault();
        event.stopImmediatePropagation();
        if (!edit) return;
        if (refusedNow) droppedInput.current += 1; // reported when input is accepted again (or by the switch)
        else setReadOnlyTouched(true);
        return;
      }
      if (!edit) return;
      // R3i item 2: "- " or "* " typed at the start of a paragraph would become folio's bullet list (the same bug as
      // the hidden button). R3j: the space is handed to folio as pasted text, an ordinary space that its list
      // autoformat (which only watches typing) does not see; the saved text is exactly what was typed.
      if (surface && !deadSurface && event.type === 'keydown' && key === ' ' && !(event as KeyboardEvent).metaKey
        && !(event as KeyboardEvent).ctrlKey && !(event as KeyboardEvent).altKey && bulletMarkerBeforeCaret(surface)) {
        event.preventDefault();
        event.stopImmediatePropagation();
        keyCounted = false;
        const data = new DataTransfer();
        data.setData('text/plain', ' ');
        surface.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
      }
      if (deadSurface) setDropped((count) => count + 1);
      else if (surface) syncRef.current.onEdit(); // pending at once: "saved" never shows over unsent typing
    };
    // Allow-list: a double-click outside the main body never reaches folio (it would open a header, footer, empty
    // header/footer slot or note editor).
    const guardClick = (event: MouseEvent) => {
      const target = event.target instanceof Element ? event.target : null;
      if (target?.closest?.('[data-tw-task-ui]')) return;
      if (target && wrapper.current?.contains(target)) lastActivity.current = Date.now();
      if (!target || event.detail < 2 || !wrapper.current?.contains(target) || !isNonBody(target)) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      // The first click of the pair may have put the body caret next to the click: the editor loses focus, so keys
      // typed "into the footnote" never land in the body unseen; the hint turns red.
      (document.activeElement as HTMLElement | null)?.blur?.();
      setReadOnlyTouched(true);
    };
    for (const type of INPUT_EVENTS) document.addEventListener(type, refuse, true);
    for (const type of CLICK_EVENTS) document.addEventListener(type, guardClick, true);
    onInputGuardRef.current?.();
    return () => {
      for (const type of INPUT_EVENTS) document.removeEventListener(type, refuse, true);
      for (const type of CLICK_EVENTS) document.removeEventListener(type, guardClick, true);
    };
  }, []);

  useEffect(() => hubClient.subscribeWs((event: HubWsEvent) => {
    if (event.docId !== docId) return;
    const payload = (event.payload ?? {}) as { flushId?: string; docRevision?: number };
    if (event.type === 'editor:flush' && payload.flushId) void sync.onFlush(payload.flushId);
    else if (event.type === 'editor:release') sync.onRelease(payload.flushId);
    else if (event.type === 'doc:revision' && typeof payload.docRevision === 'number') {
      void sync.onRevision(payload.docRevision).catch((error: unknown) =>
        noticeRef.current(error instanceof Error ? error.message : t('Nie udało się wczytać wersji z Hubu.'), 'error'));
    }
  }), [docId, sync]);

  useEffect(() => {
    // R3f item B: closing or reloading the tab with anything the hub does not hold asks first and starts the save.
    const onBeforeUnload = (event: BeforeUnloadEvent) => {
      // R3p B1: held input not typed yet, or held text shown for copying, is not in the hub either.
      const heldText = held.current.length > 0 || unplacedRef.current.length > 0;
      if (!sync.hasUnsaved() && !editorRef.current?.hasPendingChanges() && !heldText) return;
      void sync.save();
      event.preventDefault();
      event.returnValue = '';
    };
    // R3p B1: the tab really goes away: held input not typed yet is kept for this document (shown after a reload).
    const onPageHide = () => {
      if (held.current.length === 0) return;
      const next = withUnplaced(unplacedRef.current, readUnplaced(docId), heldTexts(held.current.splice(0)));
      unplacedRef.current = next;
      setUnplaced(next); // shown again if the page comes back from the back/forward cache
      writeUnplaced(docId, next);
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    window.addEventListener('pagehide', onPageHide);
    return () => {
      window.removeEventListener('beforeunload', onBeforeUnload);
      window.removeEventListener('pagehide', onPageHide);
    };
  }, [sync]);

  // R3n D3c: on a conflict with a newer hub version, the lawyer's unsaved paragraph edits next to that version.
  const conflictReason = view.conflict?.reason ?? null;
  /**
   * The comparison of the live content with its base and the hub's version (R3o B4: remembers the content it was made
   * from; S4: the hub's paragraph signatures, not only the text).
   */
  const computeEdits = async (): Promise<ConflictEdit[] | null> => {
    const from = sync.liveSnapshot();
    const base = sync.baseBytes();
    const mine = await sync.downloadBytes();
    const hub = await sync.hubCopy().catch(() => null);
    if (!base || !mine || !hub || hub.docRevision <= sync.currentRevision()) return null;
    const [b, m, h, changed, hubChanged] = await Promise.all([
      docxParagraphTexts(base), docxParagraphTexts(mine), docxParagraphTexts(hub.bytes), docxDirtyParagraphs(mine, base), docxDirtyParagraphs(hub.bytes, base),
    ]);
    if (!b || !m || !h || !sameDoc(from, sync.liveSnapshot())) return null;
    compared.current = from;
    comparedRevision.current = hub.docRevision;
    // A paragraph whose signature cannot be computed is never movable.
    return conflictEdits(b, m, h, changed ?? [...m.keys()], hubChanged ?? [...h.keys()]);
  };
  useEffect(() => {
    if (!conflictReason) return;
    let cancelled = false;
    void (async () => {
      const list = await computeEdits();
      if (!cancelled && list) setEdits({ list, moved: null });
    })();
    return () => {
      cancelled = true;
    };
  }, [conflictReason, sync]); // eslint-disable-line react-hooks/exhaustive-deps

  /** R3n D3c: one click: the hub's version is installed and the lawyer's movable edits are typed onto it. */
  const moveEdits = async () => {
    const list = edits?.list ?? [];
    // R3o B4: only over the content the comparison was made from; typing since then refreshes the comparison instead.
    const refresh = async () => {
      noticeRef.current(COMPARISON_CHANGED_MESSAGE, 'error');
      const fresh = await computeEdits();
      if (fresh) setEdits({ list: fresh, moved: null });
    };
    if (!sameDoc(compared.current, sync.liveSnapshot())) {
      await refresh();
      return;
    }
    if (!(await sync.takeHubVersion(compared.current, comparedRevision.current))) {
      // The content changed, or the hub has a later version than the one compared: compare again (nothing was moved).
      await refresh();
      return;
    }
    const current = bodyView();
    const left: ConflictEdit[] = [];
    let moved = 0;
    for (const edit of list) {
      if (edit.movable && current && edit.base !== null && edit.mine !== null && typeEdit(current, edit.paraId, edit.base, edit.mine)) moved += 1;
      else left.push({ ...edit, movable: false });
    }
    if (moved > 0) sync.onEdit();
    setEdits(left.length ? { list: left, moved } : null);
  };

  const downloadMine = async () => {
    const buffer = await sync.downloadBytes();
    if (!buffer) return;
    const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = 'moja-wersja-z-okna.docx';
    a.click();
    URL.revokeObjectURL(url);
  };

  if (loadError) return <div role="alert" className="flex-1 min-w-0 p-6 text-danger">{loadError}</div>;
  if (!initial) return <div className="flex-1 min-w-0 p-6 text-label text-muted" data-testid="folio-initial-load">{t('Wczytywanie dokumentu z Hubu… (w tym czasie okno nie przyjmuje wpisywania)')}</div>;

  const { status, conflict } = view;
  const zoomPercent = Math.round(zoom * 100);

  return (
    <div ref={folioContainerRef} className="relative flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden" data-testid="folio-view" data-doc-id={docId} data-work-mode={mode} data-save-status={status} data-doc-revision={view.revision}>
      {conflict && !sessionLost && (outerAlertMessage ? (
        // QA P1-4: the app's red banner (external change, hub restart) already explains the situation: the strip keeps its
        // actions (download, reload from the hub) but is a calm note, not a second red banner with the same reason.
        <div role="status" data-testid="folio-conflict" data-variant="secondary" className="shrink-0 px-4 py-2 border-b border-rule bg-surface text-ink text-label flex flex-wrap items-center gap-2.5">
          <span className="min-w-0 flex-1">
            {conflict.reason.trim() === outerAlertMessage.trim() ? t(WINDOW_EDITS_HELD_MESSAGE) : tm(conflict.reason)}
          </span>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium action-secondary transition-colors" onClick={() => void downloadMine()}>{t('Pobierz moją wersję (.docx)')}</button>
            <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium action-secondary transition-colors" onClick={() => void sync.reloadFromHub()}>{t('Wczytaj wersję z Hubu')}</button>
          </div>
        </div>
      ) : (
        <div role="alert" data-testid="folio-conflict" className="shrink-0 px-4 py-2 border-b border-danger-strong bg-danger-soft text-danger text-label flex flex-wrap items-center gap-2.5">
          <span className="min-w-0 flex-1">{tm(conflict.reason)}</span>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong transition-colors" onClick={() => void downloadMine()}>{t('Pobierz moją wersję (.docx)')}</button>
            <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong transition-colors" onClick={() => void sync.reloadFromHub()}>{t('Wczytaj wersję z Hubu')}</button>
          </div>
        </div>
      ))}
      {edits && edits.list.length > 0 && (
        <div data-testid="folio-conflict-edits" className="shrink-0 max-h-64 overflow-auto px-4 py-2 border-b border-rule bg-surface text-ink text-label flex flex-col gap-2">
          <div className="flex flex-wrap items-center gap-3">
            <span className="min-w-0">{edits.moved === null ? CONFLICT_EDITS_TITLE(edits.list.length) : t`Przeniesiono poprawki: ${edits.moved}. ${t(CONFLICT_LEFTOVER_MESSAGE)}`}</span>
            {edits.moved === null && edits.list.some((edit) => edit.movable) && (
              <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium action-secondary transition-colors" onClick={() => void moveEdits()}>
                {t`Przenieś moje poprawki do nowej wersji (${edits.list.filter((edit) => edit.movable).length})`}
              </button>
            )}
            {edits.moved !== null && <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium action-secondary transition-colors" onClick={() => setEdits(null)}>{t('Zamknij')}</button>}
          </div>
          <table className="w-full table-fixed border-collapse">
            <thead>
              <tr className="text-muted"><th className="text-left w-1/2 pr-2 font-medium pb-1">{t('Twoja poprawka w oknie')}</th><th className="text-left w-1/2 font-medium pb-1">{t('Ten akapit w nowej wersji z Hubu')}</th></tr>
            </thead>
            <tbody>
              {edits.list.map((edit) => (
                <tr key={edit.paraId} className="align-top border-t border-rule" data-movable={edit.movable}>
                  <td className="pr-2 py-1 break-words">{edit.mine ?? t('(akapit usunięty w oknie)')}</td>
                  <td className="py-1 break-words">{edit.hub ?? t('(brak tego akapitu w nowej wersji)')}{edit.movable ? '' : t(' (do przepisania ręcznie)')}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {readOnlyTouched && (
        <div role="alert" data-testid="folio-header-hint" className="shrink-0 px-4 py-2 border-b border-danger-strong bg-danger-soft text-danger text-label flex items-center justify-between gap-3">
          <span className="min-w-0 font-medium">{t(READ_ONLY_HINT)}</span>
          <button
            type="button"
            onClick={() => setReadOnlyTouched(false)}
            aria-label={t('Zamknij ostrzeżenie')}
            className="p-0.5 rounded-ui hover:bg-danger-strong/50 shrink-0 transition-colors"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      )}
      {dropped > 0 && (
        <div role="alert" data-testid="folio-dropped-input" className="shrink-0 px-4 py-2 border-b border-danger-strong bg-danger-soft text-danger text-label flex flex-wrap items-center gap-3">
          <span className="min-w-0 flex-1">{DROPPED_INPUT_MESSAGE(dropped)}</span>
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors" onClick={() => setDropped(0)}>{t('Rozumiem')}</button>
        </div>
      )}
      {unplaced.length > 0 && (
        <div role="alert" data-testid="folio-unplaced-input" className="shrink-0 px-4 py-2 border-b border-danger-strong bg-danger-soft text-danger text-label flex flex-col gap-1.5">
          <span className="min-w-0">{t(UNPLACED_INPUT_MESSAGE)}</span>
          {unplaced.map((text, index) => <pre key={index} className="whitespace-pre-wrap select-all bg-paper text-ink border border-rule rounded-ui px-2 py-1 font-mono text-meta">{text}</pre>)}
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong self-start transition-colors" onClick={dismissUnplaced}>{t('Rozumiem')}</button>
        </div>
      )}
      {caretMoved && (
        <div role="alert" data-testid="folio-caret-moved" className="shrink-0 px-4 py-2 border-b border-danger-strong bg-danger-soft text-danger text-label flex flex-wrap items-center gap-3">
          <span className="min-w-0 flex-1">{t(CARET_MOVED_MESSAGE)}</span>
          <button type="button" className="px-2.5 py-1 rounded-full text-meta font-medium bg-paper/90 hover:bg-paper border border-danger-strong shrink-0 transition-colors" onClick={() => setCaretMoved(false)}>{t('Rozumiem')}</button>
        </div>
      )}
      {formattingOpen && (
        <div
          data-testid="folio-bullet-hint"
          className="shrink-0 px-3 py-1 bg-bar border-b border-rule text-[11px] leading-4 text-muted flex flex-wrap items-center gap-x-2 gap-y-0.5"
        >
          <span>{t(BULLET_HINT)}</span>
          <span className="opacity-75">· {t(READ_ONLY_HINT)}</span>
        </div>
      )}
      <div
        ref={wrapper}
        data-formatting-open={formattingOpen ? 'true' : 'false'}
        className="relative flex-1 min-w-0 min-h-0 lexdocx-folio overflow-hidden"
        aria-busy={installing}
      >
        {activeRevisionCss && (
          <style data-testid="active-revision-style">{activeRevisionCss}</style>
        )}
        {taskMarkerCss && (
          <style data-testid="task-marker-style">{taskMarkerCss}</style>
        )}
        {switching && (
          <div data-testid="folio-switching" className="absolute inset-0 z-40 cursor-wait" aria-hidden="true" />
        )}
        {installing && (
          <div data-testid="folio-installing" className="absolute inset-0 z-40 cursor-wait" aria-hidden="true" />
        )}
        <IntlProvider locale={lang} messages={folioMessages(lang) as never}>
          <DocxEditor
            ref={editorRef}
            accessibleName={t('Dokument w edycji')}
            components={{ Select: FOLIO_SELECT_PL }}
            documentBuffer={initial}
            author={lawyerAuthor}
            mode={mode === 'draft' ? 'editing' : 'suggesting'}
            showToolbar={true}
            showOutline={outlineOpen}
            reviewDisplayMode={markupView}
            showReviewControls={false}
            showHeaderFooterEditing={false}
            autoOpenReviewSidebar={false}
            onEditorViewReady={(editorView) => {
              pmView.current = editorView as unknown as PmView | null;
              if (editorView && focusWhenReady.current) {
                focusWhenReady.current = false;
                window.requestAnimationFrame(() => {
                  const active = document.activeElement;
                  if (active?.matches('input, textarea, select') || active?.closest('[role="dialog"]')) return;
                  bodyView()?.focus();
                });
              }
              // R3e: a view that shows exactly the installed bytes (nothing unserialized) may become the baseline.
              if (editorView && !editorRef.current?.hasPendingChanges()) sync.viewCreated();
              if (editorView) window.requestAnimationFrame(() => applyAutoFitZoom());
            }}
            onScrollTopChange={(top) => {
              scrollTop.current = top;
              if (pillOfferedRef.current) scheduleSelectionPill();
            }}
            onSelectionTextChange={handleSelectionTextChange}
            customContextMenuItems={contextMenuItems}
            onCustomContextAction={handleCustomContextAction}
            onChange={() => {
              // Only a signal for the status and the autosave; whether there is something to save is decided by
              // comparing content (folio-sync.ts).
              if (editorRef.current?.hasPendingChanges()) sync.onEditorChange();
            }}
            onError={(error) => { const polish = polishFolioError(error.message); onNotice(polish.message, polish.kind); }}
          />
        </IntlProvider>

        {/* Step 3: Whisper-quiet floating Canvas Micro-Pill (hidden while Formatting Toolbar is open to avoid duplicating comments & zoom) */}
        {!formattingOpen && (
          <div
            data-testid="canvas-micro-pill"
            className={`absolute bottom-2.5 z-[47] inline-flex items-center gap-0.5 rounded-full bg-card/90 backdrop-blur-md border border-edge shadow-sm px-1 py-0.5 text-meta text-muted select-none transition-all ${
              commentsSidebarOpen ? 'left-3' : 'right-3'
            }`}
          >
            <button
              type="button"
              data-testid="canvas-comments-btn"
              aria-pressed={commentsSidebarOpen}
              aria-label={t`Komentarze na marginesie (${commentCount})`}
              title={t('Pokaż lub ukryj komentarze na marginesie')}
              onClick={handleToggleFolioComments}
              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full text-meta font-medium transition-colors tabular-nums ${
                commentsSidebarOpen
                  ? 'bg-selected text-heading'
                  : 'text-muted hover:text-heading hover:bg-selected/70'
              }`}
            >
              <MessageSquare className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
              <span>{commentCount}</span>
            </button>

            <span className="w-px h-3 bg-rule shrink-0" aria-hidden="true" />

            <button
              type="button"
              data-testid="canvas-markup-toggle"
              aria-pressed={markupView === 'final'}
              aria-label={
                markupView === 'all-markup'
                  ? t('Widok znaczników: Wszystkie znaczniki — przełącz na podgląd bez znaczników')
                  : t('Widok znaczników: Bez znaczników (podgląd) — przywróć wszystkie znaczniki')
              }
              title={
                markupView === 'all-markup'
                  ? t('Wszystkie znaczniki (kliknij, aby włączyć podgląd bez znaczników)')
                  : t('Bez znaczników (podgląd) — kliknij, aby pokazać wszystkie znaczniki')
              }
              onClick={() => setMarkupView((v) => (v === 'all-markup' ? 'final' : 'all-markup'))}
              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full text-meta font-medium transition-colors whitespace-nowrap ${
                markupView === 'final'
                  ? 'bg-check-soft text-check'
                  : 'text-muted hover:text-heading hover:bg-selected/70'
              }`}
            >
              {markupView === 'all-markup' ? (
                <>
                  <Eye className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                  <span className="sr-only">{t('Wszystkie')}</span>
                </>
              ) : (
                <>
                  <EyeOff className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                  <span>{t('Bez znaczników')}</span>
                </>
              )}
            </button>

            <span className="w-px h-3 bg-rule shrink-0" aria-hidden="true" />

            <div ref={zoomMenuRef} className="relative">
              <button
                type="button"
                data-testid="canvas-zoom-btn"
                aria-haspopup="menu"
                aria-expanded={zoomMenuOpen}
                aria-label={t`Powiększenie dokumentu: ${zoomPercent}%`}
                title={t('Powiększenie dokumentu')}
                onClick={() => setZoomMenuOpen((open) => !open)}
                className={`inline-flex items-center px-1.5 py-0.5 rounded-full font-mono text-meta font-medium transition-colors tabular-nums ${
                  zoomMenuOpen
                    ? 'bg-selected text-heading'
                    : 'text-muted hover:text-heading hover:bg-selected/70'
                }`}
              >
                {zoomPercent}%
              </button>
              {zoomMenuOpen && (
                <div
                  role="menu"
                  aria-label={t('Poziom powiększenia')}
                  className="absolute right-0 bottom-full mb-1.5 w-24 bg-card border border-edge rounded-[12px] shadow-dialog py-1 z-40"
                >
                  {ZOOM_PRESETS.map((preset) => {
                    const pct = Math.round(preset * 100);
                    const isCurrent = Math.abs(zoom - preset) < 0.01;
                    return (
                      <button
                        key={preset}
                        type="button"
                        role="menuitemradio"
                        aria-checked={isCurrent}
                        onClick={() => handleSelectZoom(preset)}
                        className={`w-full px-2.5 py-1 text-left font-mono text-meta tabular-nums transition-colors ${
                          isCurrent ? 'bg-selected text-heading font-medium' : 'text-ink hover:bg-surface'
                        }`}
                      >
                        {pct}%
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
          </div>
        )}
      </div>
      {/* Option B floating selection pill mounted OUTSIDE Folio's wrapper ref so capture guards never intercept it */}
      <SelectionTaskOverlay
        position={pillPos}
        onAssignTask={() => {
          const captured = latestSelectionRef.current ?? captureLiveSelection();
          hideSelectionPill();
          if (captured) onRequestAssignTaskRef.current?.(captured);
        }}
        onCopyReference={() => {
          const captured = latestSelectionRef.current ?? captureLiveSelection();
          hideSelectionPill();
          if (captured) onCopySelectionReferenceRef.current?.(captured);
        }}
      />
    </div>
  );
});

export const FolioDocumentView = memo(FolioDocumentViewInner);
