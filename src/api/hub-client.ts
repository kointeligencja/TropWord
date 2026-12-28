import type {
  ApplyResult,
  CompareWorkspaceOptions,
  CompareWorkspaceResult,
  DocumentModel,
  DocumentSnapshot,
  ExportMode,
  ExportOptions,
  ExportPdfOptions,
  ExportPdfResult,
  ExportResult,
  ExternalChangeNotice,
  LawyerDecisionRecord,
  LawyerInstructionView,
  LegalAuditReport,
  OpenChangesPerSide,
  OpenChangesPolicy,
  RedlineFileSummary,
  RedlinePreviewData,
  SaveCopyResult,
  SessionLogEntry,
  WorkMode,
  WorkspaceFileSummary,
} from '../core/types';
import { msg, t } from '../i18n';

/**
 * PR4: the stamp of a `doc:state` (WebSocket envelope or HTTP answer carrying model/snapshot/audit).
 * `stateSeq` grows per document within one hub process (`hubEpoch`); see src/api/doc-state-gate.ts.
 */
export interface StateStamp {
  stateSeq?: number;
  hubEpoch?: string;
}

export interface ActiveSessionPayload extends StateStamp {
  docId: string;
  model: DocumentModel;
  snapshot: DocumentSnapshot;
  audit: LegalAuditReport;
  logs: SessionLogEntry[];
  externalChange?: ExternalChangeNotice;
}

/**
 * QA P1-2: the hub no longer has the window's document open (typically: it restarted on the same port and started
 * with no sessions). Shown instead of the hub's raw "Nie znaleziono otwartego dokumentu o ID …".
 */
export const HUB_SESSION_LOST_MESSAGE =
  msg('Hub TropWord nie ma już otwartej sesji tego dokumentu (najczęściej po restarcie Huba), więc poprawki z okna nie zostały zapisane. Pobierz swoją wersję z okna (.docx), a potem otwórz dokument ponownie.');

/** QA P1-2: the window recovered the document's session (checkpoint .asystent.docx) after the hub restarted. */
export const HUB_SESSION_RESTORED_MESSAGE = msg('Połączono ponownie po restarcie Huba i przywrócono sesję dokumentu.');

/** QA P1-2: a hub error text for the lawyer: the raw "document not open" refusal becomes HUB_SESSION_LOST_MESSAGE. */
export function hubErrorText(error: unknown): string {
  if (typeof error !== 'string') return '';
  return /^Nie znaleziono (?:otwartego )?dokumentu\b/.test(error.trim()) ? HUB_SESSION_LOST_MESSAGE : error;
}

/**
 * QA P1-2: what the window does after a reconnect, given what the hub answered for the document it shows.
 * - `none`: the hub has the document open (or the window shows none);
 * - `reopen`: the hub lost the session and the window holds nothing the hub lacks: open the same file again
 *   (the hub restores its checkpoint) and reload the window from it;
 * - `blocked`: the hub lost the session while the window holds unsaved edits (or the file cannot be reopened):
 *   never overwrite them silently, tell the lawyer and offer a download of the window's version and a reopen.
 */
export type SessionRecovery = 'none' | 'reopen' | 'blocked';

export function planSessionRecovery(input: {
  shownDocId: string | null;
  active: { docId: string } | null;
  hasWindowEdits: boolean;
  canReopen: boolean;
}): SessionRecovery {
  if (!input.shownDocId) return 'none';
  if (input.active && input.active.docId === input.shownDocId) return 'none';
  return input.hasWindowEdits || !input.canReopen ? 'blocked' : 'reopen';
}

/** QA P1-2: the path to reopen a document with: relative to the workspace when inside it, else the absolute path. */
export function reopenPathFor(originalPath: string, workspaceDir: string | null | undefined): string {
  if (!workspaceDir) return originalPath;
  const norm = (value: string) => value.replace(/\\/g, '/').replace(/\/+$/, '');
  const dir = norm(workspaceDir);
  const file = norm(originalPath);
  return file.startsWith(`${dir}/`) ? file.slice(dir.length + 1) : originalPath;
}

export interface BootstrapInfo {
  ok: boolean;
  token: string;
  author: string;
  /** QA R2 P1-6 (variant A, additive): false when the hub started without --author / LEX_AUTHOR / saved author. */
  authorConfigured?: boolean;
  workspaceDir: string;
  hubPort?: number;
  mcpBinPath?: string;
  /** True inside TropWord.mcpb, where there is no bin/ path to configure other programs with. */
  desktopBundle?: boolean;
}

export interface HubWsEvent extends StateStamp {
  type: string;
  docId?: string;
  payload: unknown;
}

/** State of the connection with the hub shown in every panel width (UI-04). */
export type HubConnectionState = 'connected' | 'reconnecting' | 'session-lost';

/** Result of the window's save (R3 protocol). */
export type EditorSaveOutcome =
  | { status: 'applied' | 'unchanged'; docRevision: number }
  | { status: 'stale' | 'rejected'; docRevision: number; reason: string };

export const SESSION_LOST_MESSAGE =
  msg('Hub został uruchomiony ponownie i nie rozpoznaje tej karty (sesja przeglądarki wygasła). Poproś asystenta AI o ponowne otwarcie dokumentu albo otwórz nowy adres z #token=… (polecenie „tropword --print-url”).');

/** Why the window could not sign in. `no-token`: the address carried none and there is no session cookie. */
export type SignInFailure = 'no-token' | 'malformed' | 'used' | 'expired' | 'unknown' | 'refused';

export const SIGN_IN_REASONS: Record<SignInFailure, string> = {
  'no-token': msg('Ten adres nie zawiera jednorazowego klucza (#token=…), a ta przeglądarka nie ma jeszcze sesji.'),
  malformed: msg('Klucz w adresie (#token=…) jest pusty albo niepełny. Najpewniej adres nie skopiował się w całości.'),
  used: msg('Ten adres został już raz użyty. Każdy adres działa tylko raz.'),
  expired: msg('Ten adres stracił ważność. Adres działa przez 10 minut.'),
  unknown: msg('Program nie zna tego klucza. Najpewniej adres pochodzi sprzed ponownego uruchomienia albo z innego okna programu.'),
  refused: msg('Program odrzucił logowanie z tej przeglądarki (niezgodny adres strony). Otwórz adres w zwykłej przeglądarce.'),
};

export const SIGN_IN_NEXT_STEP = msg('Co zrobić: poproś asystenta AI o ponowne otwarcie dokumentu (z dodatkiem w Claude Desktop okno otworzy się samo). Przy uruchamianiu z terminala nowy adres wypisze polecenie „tropword --print-url”.');

interface RevisionResponse extends StateStamp {
  decisionMessage: string;
  /** The part of `decisionMessage` about comments kept where the decided text was (already "akapit N"); absent when none. */
  retainedCommentsNote?: string;
  model: DocumentModel;
  snapshot: DocumentSnapshot;
  audit: LegalAuditReport;
}

interface BulkRevisionResponse extends RevisionResponse {
  listedCount: number;
  unresolved: Array<{ changeId: string; locationLabel: string }>;
}

class HubApiClient {
  private token: string | null = null;
  private ws: WebSocket | null = null;
  private reconnectTimer: number | null = null;
  private wsListeners = new Set<(event: HubWsEvent) => void>();
  private statusListeners = new Set<(connected: boolean) => void>();
  private stateListeners = new Set<(state: HubConnectionState) => void>();
  private isConnected = false;
  private connectionState: HubConnectionState = 'reconnecting';
  /** R3 / BEZ-09: the document this tab shows; events of other documents are dropped here and on the hub. */
  private watchedDocId: string | null = null;
  private watchFlush = false;
  private everConnected = false;
  /** PR5: a Folio window asks the hub for models without blocks/comments (HTTP header + WebSocket subscription). */
  private slimModel = false;
  private reconnectListeners = new Set<() => void>();

  async initSession(): Promise<BootstrapInfo> {
    // PRD §5: If opened with #token=... from CLI, exchange it for HttpOnly cookie and strip URL hash immediately
    const match = window.location.hash.match(/[#&]token=([^&]*)/i);
    let failure: SignInFailure | 'server' = 'no-token';
    if (match) {
      const urlToken = match[1];
      window.history.replaceState(null, '', window.location.pathname + window.location.search);
      failure = 'malformed';
      if (/^[a-f0-9]{64}$/i.test(urlToken)) {
        const res = await fetch('/api/auth/exchange', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          credentials: 'same-origin',
          body: JSON.stringify({ token: urlToken }),
        });
        if (res.ok) {
          const data = (await res.json()) as BootstrapInfo;
          this.token = data.token;
          this.connectWebSocket();
          return data;
        }
        const body = (await res.json().catch(() => ({}))) as { reason?: string };
        // Any other status is a fault of the program, not of the key: keep the general message.
        if (res.status === 403) failure = 'refused';
        else if (res.status === 401) failure = body.reason === 'used' || body.reason === 'expired' ? body.reason : 'unknown';
        else failure = 'server';
      }
      console.warn(`[TropWord] Logowanie z adresu nieudane: ${failure}.`); // never the token itself
    }

    // A browser that already has a session stays signed in even when the link in the address was no good.
    const res = await fetch('/api/auth/bootstrap', { method: 'POST', credentials: 'same-origin' });
    if (!res.ok) {
      throw new Error(
        failure !== 'server' && (res.status === 401 || failure !== 'no-token')
          ? `${t(SIGN_IN_REASONS[failure])} ${t(SIGN_IN_NEXT_STEP)}`
          : t('Nie udało się nawiązać bezpiecznej sesji z lokalnym Hubem MCP.')
      );
    }
    const data = (await res.json()) as BootstrapInfo;
    this.token = data.token;
    this.connectWebSocket();
    return data;
  }

  /**
   * QA R3 P1: re-reads bootstrap info after a hub restart so the window adopts a changed `--author` (or unconfigured
   * author) instead of sending the pre-restart author and failing saves with HTTP 422.
   */
  async refreshSessionInfo(): Promise<BootstrapInfo | null> {
    try {
      const res = await fetch('/api/auth/bootstrap', { method: 'POST', credentials: 'same-origin' });
      if (!res.ok) return null;
      const data = (await res.json()) as BootstrapInfo;
      if (data.token) this.token = data.token;
      return data;
    } catch {
      return null;
    }
  }

  private headers(extra?: Record<string, string>): Record<string, string> {
    return {
      ...(this.token
        ? {
            'X-LexDocx-Token': this.token,
            Authorization: `Bearer ${this.token}`,
          }
        : {}),
      // P3000 (additive): a Folio window also asks for a snapshot without `anchors`/`storyAnchors` (it never reads them).
      ...(this.slimModel ? { 'X-Trop-Model': 'slim', 'X-Trop-Snapshot': 'slim' } : {}),
      ...extra,
    };
  }

  /**
   * PR5: only the Folio window may enable this (the `sheet` view reads `model.blocks`/`model.comments`). Enable it
   * before the first request that returns a model; toggling re-sends the WebSocket subscription.
   * P3000: the same switch asks for slim snapshots (no `anchors`/`storyAnchors`, `anchorsOmitted: true`).
   */
  setSlimModel(enabled: boolean): void {
    if (this.slimModel === enabled) return;
    this.slimModel = enabled;
    this.sendSubscription();
  }

  /** PR5: called after the WebSocket opens again following a disconnect (not on the first connection). */
  subscribeReconnect(listener: () => void): () => void {
    this.reconnectListeners.add(listener);
    return () => this.reconnectListeners.delete(listener);
  }

  private connectWebSocket(): void {
    if (this.ws && (this.ws.readyState === WebSocket.OPEN || this.ws.readyState === WebSocket.CONNECTING)) {
      return;
    }
    const protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
    const url = `${protocol}//${window.location.host}/ws`;

    try {
      const socket = new WebSocket(url);
      this.ws = socket;

      socket.onopen = () => {
        const reconnected = this.everConnected;
        this.everConnected = true;
        this.sendSubscription();
        this.setConnected(true);
        if (reconnected) {
          for (const listener of this.reconnectListeners) {
            try {
              listener();
            } catch {
              // Isolate listener errors
            }
          }
        }
      };

      socket.onmessage = (ev) => {
        let parsed: HubWsEvent;
        try {
          parsed = JSON.parse(String(ev.data)) as HubWsEvent;
        } catch {
          return;
        }
        // BEZ-09: a document event that is not for the document of this tab never reaches the view.
        if (parsed.docId !== undefined && parsed.docId !== this.watchedDocId) return;
        for (const listener of this.wsListeners) {
          try {
            listener(parsed);
          } catch {
            // Isolate listener errors
          }
        }
      };

      socket.onclose = () => {
        this.setConnected(false);
        this.ws = null;
        if (this.reconnectTimer !== null) window.clearTimeout(this.reconnectTimer);
        // UI-04: after a hub restart the session cookie may be gone; re-authenticate before reconnecting.
        this.reconnectTimer = window.setTimeout(() => void this.reauthenticate(), this.everConnected ? 1000 : 2500);
      };

      socket.onerror = () => {
        this.setConnected(false);
      };
    } catch {
      this.setConnected(false);
    }
  }

  private setConnected(val: boolean): void {
    this.isConnected = val;
    for (const listener of this.statusListeners) {
      listener(val);
    }
    if (val) this.setState('connected');
    else if (this.connectionState !== 'session-lost') this.setState('reconnecting');
  }

  private setState(state: HubConnectionState): void {
    this.connectionState = state;
    for (const listener of this.stateListeners) listener(state);
  }

  /** UI-04: re-reads the token with the session cookie (bootstrap) and reconnects; a lost session is a visible state. */
  async reauthenticate(): Promise<boolean> {
    try {
      const res = await fetch('/api/auth/bootstrap', { method: 'POST', credentials: 'same-origin' });
      if (res.status === 401) {
        this.setState('session-lost');
        this.reconnectTimer = window.setTimeout(() => void this.reauthenticate(), 5000);
        return false;
      }
      if (!res.ok) throw new Error(String(res.status));
      const data = (await res.json()) as BootstrapInfo;
      this.token = data.token;
      this.connectWebSocket();
      return true;
    } catch {
      this.setState('reconnecting');
      if (this.reconnectTimer !== null) window.clearTimeout(this.reconnectTimer);
      this.reconnectTimer = window.setTimeout(() => void this.reauthenticate(), 2500);
      return false;
    }
  }

  /** Fetch with one re-authentication attempt when the hub answers 401 (token changed after a restart). */
  private async authedFetch(url: string, init: RequestInit = {}): Promise<Response> {
    const run = () => fetch(url, { ...init, headers: this.headers(init.headers as Record<string, string> | undefined), credentials: 'same-origin' });
    const res = await run();
    if (res.status !== 401) return res;
    return (await this.reauthenticate()) ? run() : res;
  }

  private sendSubscription(): void {
    if (this.ws?.readyState !== WebSocket.OPEN) return;
    this.ws.send(JSON.stringify(this.watchedDocId
      ? { type: 'subscribe', docId: this.watchedDocId, flush: this.watchFlush, ...(this.slimModel ? { slimModel: true, slimSnapshot: true } : {}) }
      : { type: 'subscribe', docId: null }));
  }

  /** The tab shows this document; with `flush` the hub asks it to save before an agent's operation. */
  watchDocument(docId: string | null, options: { flush?: boolean } = {}): void {
    if (this.watchedDocId === docId && this.watchFlush === Boolean(options.flush)) return;
    this.watchedDocId = docId;
    this.watchFlush = Boolean(options.flush);
    this.sendSubscription();
  }

  /**
   * Answer to `editor:flush` (after the save): the paraIds of paragraphs with edits the hub does not hold, or
   * `unknown` when the window could not compute them (R3c: the hub then refuses agent operations on the document).
   */
  acknowledgeFlush(docId: string, flushId: string, pending: string[] | 'unknown', caretParaId?: string | null): void {
    if (this.ws?.readyState !== WebSocket.OPEN) return;
    const payload = pending === 'unknown' ? { pendingParaIds: [], pendingUnknown: true } : { pendingParaIds: pending };
    // R3n D3b: the paragraph with the lawyer's caret, only while the lawyer is active in the window.
    this.ws.send(JSON.stringify({ type: 'editor:flush-ack', docId, flushId, ...payload, ...(caretParaId ? { caretParaId } : {}) }));
  }

  /**
   * Zadania dla Asystenta (1A): publishes this window's live selection/caret (RAM only on Hub) or clears it (`null`).
   */
  sendSelection(
    docId: string,
    selection: {
      kind: 'range' | 'caret';
      stableIds: string[];
      quote: string;
      quoteTruncated?: boolean;
      prefix?: string;
      suffix?: string;
      docRevision: number;
      windowHasUnsavedEdits?: boolean;
    } | null,
  ): void {
    if (this.ws?.readyState !== WebSocket.OPEN) return;
    if (this.watchedDocId !== docId) return;
    this.ws.send(JSON.stringify({ type: 'editor:selection', docId, selection }));
  }

  subscribeState(listener: (state: HubConnectionState) => void): () => void {
    this.stateListeners.add(listener);
    listener(this.connectionState);
    return () => this.stateListeners.delete(listener);
  }

  async getWorkingCopy(docId: string): Promise<{ bytes: ArrayBuffer; docRevision: number; savedFrom?: string }> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/working-copy`);
    if (!res.ok) {
      const data = await res.json().catch(() => ({}));
      throw new Error(hubErrorText(data.error) || t('Nie udało się pobrać kopii roboczej z Hubu.'));
    }
    const savedFrom = res.headers.get('X-LexDocx-Saved-From') ?? undefined;
    return { bytes: await res.arrayBuffer(), docRevision: Number(res.headers.get('X-LexDocx-Doc-Revision')), savedFrom };
  }

  async paraIdMap(docId: string): Promise<{ docRevision: number; paraIds: Record<string, string> }> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/para-ids`);
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się odczytać akapitów dokumentu.'));
    return data;
  }

  async editorSave(docId: string, baseRevision: number, bytes: ArrayBuffer): Promise<EditorSaveOutcome> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/editor-save`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/octet-stream', 'X-LexDocx-Base-Revision': String(baseRevision) },
      body: bytes,
    });
    const data = await res.json().catch(() => ({}));
    if (res.status === 409) return { status: 'stale', docRevision: Number(data.docRevision), reason: hubErrorText(data.error) || String(data.error) };
    if (res.status === 400 || res.status === 422) {
      return {
        status: 'rejected',
        docRevision: Number.isFinite(Number(data.docRevision)) ? Number(data.docRevision) : baseRevision,
        reason: String(hubErrorText(data.error) || t('Nie udało się zapisać poprawek z okna.')),
      };
    }
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się zapisać poprawek z okna.'));
    return data as EditorSaveOutcome;
  }

  subscribeWs(
    listener: (event: HubWsEvent) => void
  ): () => void {
    this.wsListeners.add(listener);
    return () => this.wsListeners.delete(listener);
  }

  subscribeStatus(listener: (connected: boolean) => void): () => void {
    this.statusListeners.add(listener);
    listener(this.isConnected);
    return () => this.statusListeners.delete(listener);
  }

  /** R3h: `docId` (the document the window last showed) becomes the active one when it is open in the hub. */
  async getActiveSession(docId?: string | null): Promise<ActiveSessionPayload | null> {
    return (await this.getActiveSessionInfo(docId)).active;
  }

  /**
   * QA P1-2: the active session together with the hub process epoch (`hubEpoch`, also when no document is open, so
   * the window can tell a restarted hub from the one it knew). `hubEpoch` is undefined for older hubs.
   */
  async getActiveSessionInfo(docId?: string | null): Promise<{ active: ActiveSessionPayload | null; hubEpoch?: string }> {
    const res = await fetch(docId ? `/api/documents/active?docId=${encodeURIComponent(docId)}` : '/api/documents/active', {
      headers: this.headers(),
      credentials: 'same-origin',
    });
    if (!res.ok) throw new Error(t('Nie udało się pobrać aktywnego dokumentu.'));
    const data = (await res.json()) as { active: ActiveSessionPayload | null; hubEpoch?: string };
    const hubEpoch = typeof data.hubEpoch === 'string' ? data.hubEpoch : data.active?.hubEpoch;
    return { active: data.active ?? null, ...(hubEpoch ? { hubEpoch } : {}) };
  }

  async listWorkspaceFiles(): Promise<{
    workspaceDir: string;
    activeDocId: string | null;
    files: WorkspaceFileSummary[];
    redlineFiles?: RedlineFileSummary[];
    /** QA R4 F4 (additive): `.final.docx` / `.klient.docx` the lawyer sent, offered as "Wersja A" of a comparison. */
    sentFiles?: WorkspaceFileSummary[];
  }> {
    const res = await fetch('/api/workspace/files', {
      headers: this.headers(),
      credentials: 'same-origin',
    });
    if (!res.ok) throw new Error(t('Nie udało się wczytać listy dokumentów.'));
    return res.json();
  }

  /** R6: fetches read-only metadata for a `.redline.docx` comparison file (never creates a session). */
  async getRedlinePreview(relativePath: string): Promise<RedlinePreviewData> {
    const res = await fetch(`/api/redlines/preview?file=${encodeURIComponent(relativePath)}`, {
      headers: this.headers(),
      credentials: 'same-origin',
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się otworzyć podglądu porównania.'));
    }
    return data as RedlinePreviewData;
  }

  /** R6: fetches in-memory `.redline.docx` bytes enriched with `w14:paraId` for read-only Folio rendering. */
  async getRedlinePreviewBytes(bytesUrl: string): Promise<ArrayBuffer> {
    const res = await fetch(bytesUrl, {
      headers: this.headers(),
      credentials: 'same-origin',
    });
    if (!res.ok) {
      const data = await res.json().catch(() => ({}));
      throw new Error(hubErrorText(data.error) || t('Nie udało się wczytać pliku porównania.'));
    }
    return res.arrayBuffer();
  }

  async openDocument(filePath: string, mode: WorkMode = 'review'): Promise<ActiveSessionPayload> {
    const res = await fetch('/api/documents/open', {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify({ filePath, mode }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Błąd otwierania dokumentu.'));
    return data;
  }

  async createDocument(input: {
    fileName: string;
    template: import('../core/document-templates').DocumentTemplateId;
    fontPreset: import('../core/document-templates').DocumentFontPreset;
  }): Promise<ActiveSessionPayload> {
    const res = await this.authedFetch('/api/workspace/create', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(input),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się utworzyć nowego dokumentu.'));
    return data as ActiveSessionPayload;
  }

  async uploadDocx(file: File): Promise<ActiveSessionPayload> {
    const buf = await file.arrayBuffer();
    const res = await fetch('/api/workspace/upload', {
      method: 'POST',
      headers: this.headers({
        'Content-Type': 'application/octet-stream',
        'X-File-Name': encodeURIComponent(file.name),
      }),
      credentials: 'same-origin',
      body: buf,
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      const fallback = res.status === 413
        ? t('Plik przekracza maksymalny rozmiar 25 MB i nie został zapisany.')
        : t('Nie udało się wgrać pliku .docx.');
      throw new Error(hubErrorText(data.error) || fallback);
    }
    return data;
  }

  async setWorkMode(docId: string, mode: WorkMode): Promise<void> {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/mode`, {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify({ mode }),
    });
    if (!res.ok) {
      const data = await res.json().catch(() => ({}));
      throw new Error(hubErrorText(data.error) || t('Błąd zmiany trybu pracy.'));
    }
  }

  async resolveChange(
    docId: string,
    changeId: string,
    action: 'accept' | 'reject' | 'approve'
  ): Promise<RevisionResponse & { result: ApplyResult }> {
    const res = await fetch(
      `/api/documents/${encodeURIComponent(docId)}/changes/${encodeURIComponent(changeId)}/${action}`,
      {
        method: 'POST',
        headers: this.headers({ 'Content-Type': 'application/json' }),
        credentials: 'same-origin',
      }
    );
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się przetworzyć zmiany.'));
    return data;
  }

  async approveChanges(
    docId: string,
    changeIds: string[]
  ): Promise<{
    approvedCount: number;
    requestedCount: number;
    approvedChangeIds: string[];
    decisions: LawyerDecisionRecord[];
    stoppedAt?: { changeId: string; reason: string };
    decisionMessage: string;
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
  } & StateStamp> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/changes/approve-batch`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ changeIds }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się przyjąć zmian Asystenta.'));
    return data;
  }

  async acceptAllChanges(
    docId: string,
    onlyAuthor?: string
  ): Promise<BulkRevisionResponse & { acceptedCount: number }> {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/changes/accept-all`, {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify({ onlyAuthor }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się przyjąć wszystkich zmian.'));
    return data;
  }

  async rejectAllChanges(
    docId: string,
    onlyAuthor: string
  ): Promise<BulkRevisionResponse & { rejectedCount: number }> {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/changes/reject-all`, {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify({ onlyAuthor }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Błąd obsługi zmiany.'));
    return data;
  }

  /** R4g D9: deletes a whole thread of the assistant; without `confirm` the hub answers with the numbers and refuses. */
  async deleteAssistantCommentThread(
    docId: string,
    commentId: string,
    confirm: boolean
  ): Promise<{ removedComments: number; removedRepliesByOthers: number; model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport; logs: SessionLogEntry[] } & StateStamp> {
    const res = await fetch(
      `/api/documents/${encodeURIComponent(docId)}/comments/${encodeURIComponent(commentId)}/delete-thread`,
      { method: 'POST', headers: this.headers({ 'Content-Type': 'application/json' }), credentials: 'same-origin', body: JSON.stringify({ confirm }) }
    );
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się usunąć wątku komentarzy.'));
    return data;
  }

  /** R4g B5: marks a comment of the lawyer internal (or takes the mark off). */
  async setCommentInternal(
    docId: string,
    commentId: string,
    internal: boolean
  ): Promise<{ model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport; logs: SessionLogEntry[] } & StateStamp> {
    const res = await fetch(
      `/api/documents/${encodeURIComponent(docId)}/comments/${encodeURIComponent(commentId)}/internal`,
      { method: 'POST', headers: this.headers({ 'Content-Type': 'application/json' }), credentials: 'same-origin', body: JSON.stringify({ internal }) }
    );
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się oznaczyć komentarza.'));
    return data;
  }

  /** R-WC5 (G4): explicitly confirms or revokes an author alias as the lawyer's own for this document. */
  async setAuthorAlias(
    docId: string,
    alias: string,
    treatAsOwn = true,
  ): Promise<{
    ok: boolean;
    docId: string;
    alias: string;
    treatAsOwn: boolean;
    confirmedAuthorAliases: string[];
    model: DocumentModel;
    snapshot: DocumentSnapshot;
    audit: LegalAuditReport;
    logs: SessionLogEntry[];
  } & StateStamp> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/author-aliases`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ alias, treatAsOwn }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się zapisać decyzji o aliasie autora.'));
    return data;
  }

  async resolveComment(
    docId: string,
    commentId: string,
    resolved: boolean
  ): Promise<{ model: DocumentModel; snapshot: DocumentSnapshot; audit: LegalAuditReport } & StateStamp> {
    const res = await fetch(
      `/api/documents/${encodeURIComponent(docId)}/comments/${encodeURIComponent(commentId)}/resolve`,
      {
        method: 'POST',
        headers: this.headers({ 'Content-Type': 'application/json' }),
        credentials: 'same-origin',
        body: JSON.stringify({ resolved }),
      }
    );
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się zaktualizować wątku.'));
    return data;
  }

  async resetToOriginal(docId: string): Promise<ActiveSessionPayload> {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/reset`, {
      method: 'POST',
      headers: this.headers(),
      credentials: 'same-origin',
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się przywrócić oryginału.'));
    return data;
  }

  /** R-WC1 / G2: discards the in-memory session and reloads the document from disk. */
  async reloadDocument(docId: string, confirm = false): Promise<ActiveSessionPayload & { reloadedFrom?: string }> {
    const res = await this.authedFetch('/api/reload', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ docId, ...(confirm ? { confirm: true } : {}) }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      const err = new Error(hubErrorText(data.error) || t('Nie udało się przeładować dokumentu z dysku.')) as Error & { code?: string };
      if (typeof data.code === 'string') err.code = data.code;
      throw err;
    }
    return data;
  }

  async applyLawyerProposal<T>(
    docId: string,
    tool: 'propose_insert_paragraph' | 'propose_comment',
    args: Record<string, unknown>
  ): Promise<{ tool: string; result: T }> {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/manual-proposal/${tool}`, {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify(args),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Błąd ręcznej edycji.'));
    return data;
  }

  async callMcpTool<T = unknown>(
    tool: string,
    args: Record<string, unknown>
  ): Promise<{ tool: string; result: T }> {
    const res = await fetch('/api/mcp/call', {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify({ tool, args }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Błąd wywołania narzędzia MCP.'));
    return data;
  }

  async exportForClient(
    docId: string,
    mode: ExportMode,
    lawyerAuthor: string,
    options: ExportOptions = {}
  ): Promise<ExportResult> {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/export`, {
      method: 'POST',
      headers: this.headers({ 'Content-Type': 'application/json' }),
      credentials: 'same-origin',
      body: JSON.stringify({ mode, lawyerAuthor, ...options }),
    });
    const data = await res.json();
    if (!res.ok) {
      const err = new Error(hubErrorText(data.error) || t('Błąd eksportu dokumentu.')) as Error & {
        code?: string;
        outputFileName?: string;
      };
      if (typeof data.code === 'string') err.code = data.code;
      if (typeof data.outputFileName === 'string') err.outputFileName = data.outputFileName;
      throw err;
    }
    return data;
  }

  /** EKS-08: what blocks each export for the current revision of the document, from the trial export in the hub. */
  async getExportInfo(docId: string): Promise<
    Pick<DocumentSnapshot, 'docRevision' | 'exportInfoRevision' | 'clientExportBlockers' | 'cleanExportBlockers' | 'assistantComments' | 'clientExportBlockersWithComments' | 'hiddenText' | 'authorAliasWarnings' | 'confirmedAuthorAliases' | 'missingFonts'>
  > {
    const res = await fetch(`/api/documents/${encodeURIComponent(docId)}/export-info`, {
      headers: this.headers(),
      credentials: 'same-origin',
    });
    const data = await res.json();
    if (!res.ok) throw new Error(hubErrorText(data.error) || t('Nie udało się sprawdzić, czy eksport jest możliwy.'));
    return data;
  }

  /** R6c: exports a PDF of the clean final document (`X.final.pdf`). */
  async exportPdf(
    docId: string,
    lawyerAuthor: string,
    options: ExportPdfOptions = {},
  ): Promise<ExportPdfResult> {
    const res = await this.authedFetch('/api/export-pdf', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ docId, lawyerAuthor, ...options }),
    });
    const data = await res.json().catch(() => null);
    if (data && typeof data.ok === 'boolean') {
      return data as ExportPdfResult;
    }
    throw new Error(hubErrorText(data?.error) || t('Nie udało się zapisać pliku PDF.'));
  }

  /** R6b: compares two original workspace .docx files and saves `<stem of right>.redline.docx`. */
  async compareWorkspaceDocuments(options: CompareWorkspaceOptions): Promise<CompareWorkspaceResult> {
    const res = await this.authedFetch('/api/compare', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(options),
    });
    const data = await res.json().catch(() => null);
    if (data && typeof data.ok === 'boolean') {
      return data as CompareWorkspaceResult;
    }
    throw new Error(hubErrorText(data?.error) || t('Nie udało się porównać wersji dokumentów.'));
  }

  /** R-WC3 (G2): compares the live session (or live window bytes) against the externally modified file on disk (redline). */
  async compareSessionWithDisk(
    docId: string,
    options: {
      target?: 'oryginał' | 'kopia robocza';
      openChanges?: OpenChangesPolicy | OpenChangesPerSide;
      overwrite?: boolean;
      windowBytes?: Uint8Array;
    } = {},
  ): Promise<CompareWorkspaceResult> {
    const { windowBytes, ...rest } = options;
    const hasBytes = Boolean(windowBytes && windowBytes.byteLength > 0);
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/compare-disk`, {
      method: 'POST',
      headers: hasBytes
        ? {
            'Content-Type': 'application/octet-stream',
            'X-LexDocx-Compare-Options': encodeURIComponent(JSON.stringify(rest)),
          }
        : { 'Content-Type': 'application/json' },
      body: hasBytes
        ? new Uint8Array(windowBytes!.buffer, windowBytes!.byteOffset, windowBytes!.byteLength).slice()
        : JSON.stringify(rest),
    });
    const data = await res.json().catch(() => null);
    if (data && typeof data.ok === 'boolean') {
      return data as CompareWorkspaceResult;
    }
    throw new Error(hubErrorText(data?.error) || t('Nie udało się porównać sesji z wersją na dysku.'));
  }

  /** R-WC3 (G1 / G2): saves the live session (or live window bytes) as a new standalone `.docx` copy without modifying disk files. */
  async saveSessionAsCopy(docId: string, windowBytes?: Uint8Array): Promise<SaveCopyResult & { logs?: SessionLogEntry[] }> {
    const hasBytes = Boolean(windowBytes && windowBytes.byteLength > 0);
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/save-copy`, {
      method: 'POST',
      headers: { 'Content-Type': hasBytes ? 'application/octet-stream' : 'application/json' },
      body: hasBytes
        ? new Uint8Array(windowBytes!.buffer, windowBytes!.byteOffset, windowBytes!.byteLength).slice()
        : JSON.stringify({}),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się zapisać kopii sesji.'));
    }
    return data as SaveCopyResult & { logs?: SessionLogEntry[] };
  }

  /** Zadania dla Asystenta (1B): adds a private task to X.asystent.session.json. */
  async createLawyerInstruction(
    docId: string,
    input: {
      instruction: string;
      anchor: { stableIds: string[]; quote: string; prefix?: string; suffix?: string };
    },
  ): Promise<{ task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] }> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/instructions`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(input),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się dodać zadania dla Asystenta.'));
    }
    return data as { task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] };
  }

  /** Zadania dla Asystenta (1B): updates text, done state, or anchor of an existing task. */
  async updateLawyerInstruction(
    docId: string,
    id: string,
    patch: {
      instruction?: string;
      done?: boolean;
      anchor?: { stableIds: string[]; quote: string; prefix?: string; suffix?: string };
      expectedUpdatedAt?: string;
    },
  ): Promise<{ task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] }> {
    const res = await this.authedFetch(
      `/api/documents/${encodeURIComponent(docId)}/instructions/${encodeURIComponent(id)}`,
      {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(patch),
      },
    );
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      const err = new Error(hubErrorText(data.error) || t('Nie udało się zaktualizować zadania dla Asystenta.')) as Error & {
        status?: number;
        code?: string;
      };
      err.status = res.status;
      if (typeof data.code === 'string') err.code = data.code;
      throw err;
    }
    return data as { task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] };
  }

  /** Zadania dla Asystenta (1B): deletes a task. */
  async deleteLawyerInstruction(
    docId: string,
    id: string,
  ): Promise<{ removedId: string; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] }> {
    const res = await this.authedFetch(
      `/api/documents/${encodeURIComponent(docId)}/instructions/${encodeURIComponent(id)}`,
      { method: 'DELETE' },
    );
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się usunąć zadania dla Asystenta.'));
    }
    return data as { removedId: string; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] };
  }

  /** Zadania dla Asystenta (1B): restores a recently deleted task verbatim (same id, seq, links, done state). */
  async restoreLawyerInstruction(
    docId: string,
    id: string,
  ): Promise<{ task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] }> {
    const res = await this.authedFetch(
      `/api/documents/${encodeURIComponent(docId)}/instructions/${encodeURIComponent(id)}/restore`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({}),
      },
    );
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się przywrócić usuniętego zadania.'));
    }
    return data as { task: LawyerInstructionView; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] };
  }

  /** Zadania dla Asystenta (1B): deletes all completed tasks (`status === 'done'`). */
  async clearDoneLawyerInstructions(
    docId: string,
  ): Promise<{ removedCount: number; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] }> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/instructions/clear-done`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({}),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się usunąć zrobionych zadań.'));
    }
    return data as { removedCount: number; lawyerInstructions: LawyerInstructionView[]; logs?: SessionLogEntry[] };
  }

  /** Zadania dla Asystenta: returns active push targets (`--wait-for-tasks`/Claude hook waiters + bound T3 Code thread). */
  async getTaskListeners(docId?: string): Promise<{
    listenerCount: number;
    waitForTasksCount: number;
    t3Bound: boolean;
    t3ThreadId?: string;
    claudeHookConnected: boolean;
    claudeHookListenerCount: number;
    lastDispatchSeq: number;
  }> {
    const query = docId ? `?docId=${encodeURIComponent(docId)}` : '';
    const res = await this.authedFetch(`/api/instructions/listeners${query}`);
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      return {
        listenerCount: 0,
        waitForTasksCount: 0,
        t3Bound: false,
        claudeHookConnected: false,
        claudeHookListenerCount: 0,
        lastDispatchSeq: 0,
      };
    }
    return {
      listenerCount: typeof data.listenerCount === 'number' ? data.listenerCount : 0,
      waitForTasksCount: typeof data.waitForTasksCount === 'number' ? data.waitForTasksCount : 0,
      t3Bound: data.t3Bound === true,
      ...(typeof data.t3ThreadId === 'string' ? { t3ThreadId: data.t3ThreadId } : {}),
      claudeHookConnected: data.claudeHookConnected === true,
      claudeHookListenerCount:
        typeof data.claudeHookListenerCount === 'number' ? data.claudeHookListenerCount : 0,
      lastDispatchSeq: typeof data.lastDispatchSeq === 'number' ? data.lastDispatchSeq : 0,
    };
  }

  /** Zadania dla Asystenta: unbinds any T3 Code thread target currently linked to this Hub. */
  async unbindT3Thread(): Promise<{ removed: boolean; listenerCount: number; t3Bound: boolean }> {
    const res = await this.authedFetch('/api/instructions/t3-target', { method: 'DELETE' });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się odłączyć wątku T3 Code.'));
    }
    return {
      removed: data.removed === true,
      listenerCount: typeof data.listenerCount === 'number' ? data.listenerCount : 0,
      t3Bound: data.t3Bound === true,
    };
  }

  /** Zadania dla Asystenta: pushes open tasks (or specific `taskIds`) to listening watchers or a bound T3 Code thread. */
  async dispatchLawyerInstructions(
    docId: string,
    mode: 'manual' | 'auto' = 'manual',
    taskIds?: readonly string[],
  ): Promise<{
    dispatchSeq: number;
    listenerCount: number;
    deliveredCount: number;
    deliveredVia?: 'wait' | 't3' | 'none';
    deliveryError?: string;
    taskCount: number;
    dispatchedAt: string;
    logs?: SessionLogEntry[];
  }> {
    const res = await this.authedFetch(`/api/documents/${encodeURIComponent(docId)}/instructions/dispatch`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ mode, ...(taskIds && taskIds.length > 0 ? { taskIds } : {}) }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(hubErrorText(data.error) || t('Nie udało się wysłać zadań do Asystenta.'));
    }
    return data as {
      dispatchSeq: number;
      listenerCount: number;
      deliveredCount: number;
      deliveredVia?: 'wait' | 't3' | 'none';
      deliveryError?: string;
      taskCount: number;
      dispatchedAt: string;
      logs?: SessionLogEntry[];
    };
  }
}

export const hubClient = new HubApiClient();
