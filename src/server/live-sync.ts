import crypto from 'node:crypto';
import type http from 'node:http';
import { WebSocketServer, WebSocket } from 'ws';
import type { LexDocxHubService } from '../hub/hub-service';
import type { EditorFlushAck } from '../hub/editor-sync';
import type { DocumentModel, DocumentSnapshot } from '../core/types';
import { isDocumentModel, isDocumentSnapshot, slimModelForFolio, slimSnapshotForFolio } from './http-guards';
import { hashSession, type createBrowserSessions } from './browser-sessions';

type BrowserSessions = ReturnType<typeof createBrowserSessions>;

export interface LiveSyncOptions {
  server: http.Server;
  hub: LexDocxHubService;
  sessions: Pick<BrowserSessions, 'cookieSession' | 'liveSessions'>;
  isAllowedHost: (host: string | undefined) => boolean;
  isAllowedOrigin: (origin: string | undefined) => boolean;
  /** R3: how long an agent's operation waits for the editing window's save. */
  editorFlushTimeoutMs: number;
  /** Explicit --dev mode: the Vite HMR WebSocket path is left to Vite (any other non-/ws upgrade is destroyed). */
  viteWsPath?: string;
}

export interface LiveSync {
  broadcast: (data: { docId?: string; type?: string; payload?: unknown }) => void;
  connectedCount: () => number;
  /** Shutdown step 1 (before `hub.close()`): the hub stops waiting on windows. */
  detachFlushGate: () => void;
  /** Shutdown step 2 (after `hub.close()`): drops every window's WebSocket. */
  terminateClients: () => void;
  /** Shutdown step 3 (after the HTTP server closed): closes the WebSocket server. */
  close: () => void;
}

/**
 * Live sync of the editing windows: the `/ws` WebSocket (Origin + HttpOnly session-cookie upgrade auth, PRD §5),
 * per-document subscriptions with PR5/P3000 slim `doc:state` transfer, the R3 flush/caret gate and the R3o S5 session expiry.
 */
export function attachLiveSync({
  server, hub, sessions, isAllowedHost, isAllowedOrigin, editorFlushTimeoutMs, viteWsPath,
}: LiveSyncOptions): LiveSync {
  const { cookieSession, liveSessions } = sessions;

  // WebSocket Server with Origin + session authentication (PRD §5)
  const wss = new WebSocketServer({ noServer: true });
  const connectedBrowsers = new Set<WebSocket>();
  /** R3 / BEZ-09: the document each window watches; events of a document go only to its windows (audit A7). */
  const subscriptions = new Map<WebSocket, { docId: string; flush: boolean; slimModel: boolean; slimSnapshot: boolean }>();
  /** Zadania dla Asystenta (1A): ephemeral per-WebSocket window id for RAM-only live selection tracking. */
  const windowIds = new Map<WebSocket, string>();

  const send = (ws: WebSocket, data: unknown) => {
    if (ws.readyState === WebSocket.OPEN) ws.send(typeof data === 'string' ? data : JSON.stringify(data));
  };
  const broadcast = (data: { docId?: string; type?: string; payload?: unknown }) => {
    // PR5: a `doc:state` is serialized at most once per kind of subscriber (full: clients that ask for the full model, default; slim model;
    // P3000: slim model + slim snapshot, the Folio window), each only when a window that needs it is subscribed.
    const statePayload = data.type === 'doc:state' ? (data.payload as { model?: unknown; snapshot?: unknown } | undefined) : undefined;
    const canSlimModel = isDocumentModel(statePayload?.model);
    const canSlimSnapshot = isDocumentSnapshot(statePayload?.snapshot);
    const encoded = new Map<string, string>();
    for (const ws of connectedBrowsers) {
      const sub = subscriptions.get(ws);
      if (data.docId !== undefined && sub?.docId !== data.docId) continue;
      const slimModel = canSlimModel && sub?.slimModel === true;
      const slimSnapshot = canSlimSnapshot && sub?.slimSnapshot === true;
      const kind = `${slimModel ? 'm' : ''}${slimSnapshot ? 's' : ''}`;
      let text = encoded.get(kind);
      if (text === undefined) {
        text = kind === ''
          ? JSON.stringify(data)
          : JSON.stringify({
            ...data,
            payload: {
              ...statePayload,
              ...(slimModel ? { model: slimModelForFolio(statePayload!.model as DocumentModel) } : {}),
              ...(slimSnapshot ? { snapshot: slimSnapshotForFolio(statePayload!.snapshot as DocumentSnapshot) } : {}),
            },
          });
        encoded.set(kind, text);
      }
      send(ws, text);
    }
  };

  hub.subscribe((event) => {
    broadcast(event);
  });
  // R3: before an agent's operation the windows of that document save their pending edits and answer
  // (editor:flush-ack). The hub waits at most editorFlushTimeoutMs, then goes on (decision 7).
  const pendingFlushes = new Map<string, { docId: string; waiting: Set<WebSocket>; pending: Set<string>; caret: Map<WebSocket, string>; unknown: boolean; done: () => void }>();
  hub.setEditorFlushGate((docId, docRevision) => {
    const windows = [...connectedBrowsers].filter((ws) => {
      const sub = subscriptions.get(ws);
      return sub?.docId === docId && sub.flush && ws.readyState === WebSocket.OPEN;
    });
    if (windows.length === 0) return Promise.resolve(null);
    const flushId = crypto.randomBytes(8).toString('hex');
    const started = Date.now();
    return new Promise<EditorFlushAck>((resolve) => {
      const entry = {
        docId, waiting: new Set(windows), pending: new Set<string>(), caret: new Map<WebSocket, string>(), unknown: false,
        done: () => {
          clearTimeout(timer);
          pendingFlushes.delete(flushId);
          resolve({ flushId, pendingParaIds: [...entry.pending], waitedMs: Date.now() - started, timedOut: entry.waiting.size > 0, ...(entry.unknown ? { unknown: true } : {}), ...(entry.caret.size ? { caretParaIds: [...new Set(entry.caret.values())] } : {}) });
        },
      };
      const timer = setTimeout(() => entry.done(), editorFlushTimeoutMs);
      pendingFlushes.set(flushId, entry);
      for (const ws of windows) send(ws, { type: 'editor:flush', docId, payload: { flushId, docRevision } });
    });
  });
  const acknowledgeFlush = (ws: WebSocket, flushId: unknown, docId: unknown, pendingParaIds: unknown, pendingUnknown: unknown, caretParaId: unknown) => {
    const entry = typeof flushId === 'string' ? pendingFlushes.get(flushId) : undefined;
    if (!entry || entry.docId !== docId || !entry.waiting.has(ws)) return;
    entry.waiting.delete(ws);
    if (pendingUnknown === true) entry.unknown = true;
    if (Array.isArray(pendingParaIds)) {
      for (const id of pendingParaIds) if (typeof id === 'string' && /^[0-9A-Fa-f]{1,8}$/.test(id)) entry.pending.add(id.toUpperCase());
    }
    // R3n D3b: the paragraph with the lawyer's caret (only while the lawyer is active in the window). R3o S3: kept per
    // window, so a window that closes before the flush ends takes its caret with it (dropWindow).
    if (typeof caretParaId === 'string' && /^[0-9A-Fa-f]{1,8}$/.test(caretParaId)) entry.caret.set(ws, caretParaId.toUpperCase());
    if (entry.waiting.size === 0) entry.done();
  };
  const dropWindow = (ws: WebSocket) => {
    subscriptions.delete(ws);
    const windowId = windowIds.get(ws);
    if (windowId) hub.clearWindowSelection(windowId);
    for (const [, entry] of pendingFlushes) {
      entry.caret.delete(ws);
      if (entry.waiting.delete(ws) && entry.waiting.size === 0) entry.done();
    }
  };

  server.on('upgrade', (req, socket, head) => {
    const pathname = req.url?.split('?', 1)[0];
    if (!isAllowedHost(req.headers.host) || !isAllowedOrigin(req.headers.origin)) {
      socket.write('HTTP/1.1 403 Forbidden\r\n\r\n');
      socket.destroy();
      return;
    }
    if (pathname !== '/ws') {
      if (viteWsPath === undefined || pathname !== viteWsPath) socket.destroy();
      return;
    }

    const authed = cookieSession(req.headers) !== undefined;

    if (!authed) {
      socket.write('HTTP/1.1 401 Unauthorized\r\n\r\n');
      socket.destroy();
      return;
    }

    wss.handleUpgrade(req, socket, head, (ws) => {
      wss.emit('connection', ws, req);
    });
  });

  // R3o S5: a window's WebSocket lives only as long as the browser session it was opened with; at the session's expiry
  // the hub closes it (the window then asks bootstrap, which refuses, and shows the lost session).
  const SESSION_CLOSE_CODE = 4401;
  const watchSessionExpiry = (ws: WebSocket, req: http.IncomingMessage) => {
    const id = cookieSession(req.headers);
    if (!id) return;
    const hash = hashSession(id);
    let timer: NodeJS.Timeout | undefined;
    const arm = () => {
      const expires = liveSessions().get(hash);
      if (expires === undefined) {
        ws.close(SESSION_CLOSE_CODE, 'session expired');
        return;
      }
      timer = setTimeout(arm, Math.min(Math.max(expires - Date.now(), 0) + 5, 2 ** 31 - 1));
      timer.unref();
    };
    arm();
    ws.on('close', () => clearTimeout(timer));
  };

  wss.on('connection', (ws, req: http.IncomingMessage) => {
    connectedBrowsers.add(ws);
    const windowId = crypto.randomBytes(6).toString('hex');
    windowIds.set(ws, windowId);
    watchSessionExpiry(ws, req);
    broadcast({ type: 'clients:count', payload: { count: connectedBrowsers.size } } as { docId?: string });
    send(ws, { type: 'tasks:listeners', payload: hub.getTaskListenersEvent() });

    ws.on('message', (raw) => {
      let message: { type?: unknown; docId?: unknown; flush?: unknown; slimModel?: unknown; slimSnapshot?: unknown; flushId?: unknown; pendingParaIds?: unknown; pendingUnknown?: unknown; caretParaId?: unknown; selection?: unknown };
      try {
        message = JSON.parse(String(raw));
      } catch {
        return;
      }
      if (message.type === 'subscribe') {
        if (typeof message.docId === 'string' && message.docId) {
          const prevDocId = subscriptions.get(ws)?.docId;
          if (prevDocId && prevDocId !== message.docId) hub.clearWindowSelection(windowId);
          subscriptions.set(ws, { docId: message.docId, flush: message.flush === true, slimModel: message.slimModel === true, slimSnapshot: message.slimSnapshot === true });
          // R3d: the window (and the tests) can wait for this instead of a wall-clock delay.
          send(ws, { type: 'subscribed', docId: message.docId, payload: {
            flush: message.flush === true,
            ...(message.slimModel === true ? { slimModel: true } : {}),
            ...(message.slimSnapshot === true ? { slimSnapshot: true } : {}),
          } });
        } else {
          dropWindow(ws);
        }
      } else if (message.type === 'editor:flush-ack') {
        acknowledgeFlush(ws, message.flushId, message.docId, message.pendingParaIds, message.pendingUnknown, message.caretParaId);
      } else if (message.type === 'editor:selection') {
        if (typeof message.docId === 'string' && message.docId && subscriptions.get(ws)?.docId === message.docId) {
          hub.setWindowSelection(message.docId, windowId, message.selection);
        }
      }
    });

    ws.on('close', () => {
      connectedBrowsers.delete(ws);
      dropWindow(ws);
      windowIds.delete(ws);
      broadcast({ type: 'clients:count', payload: { count: connectedBrowsers.size } } as { docId?: string });
    });
  });

  return {
    broadcast,
    connectedCount: () => connectedBrowsers.size,
    detachFlushGate: () => hub.setEditorFlushGate(null),
    terminateClients: () => {
      for (const ws of connectedBrowsers) ws.terminate();
    },
    close: () => {
      wss.close();
    },
  };
}
