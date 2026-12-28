import crypto from 'node:crypto';
import fs from 'node:fs';
import type http from 'node:http';
import path from 'node:path';
import type express from 'express';
import { ensureStateDir } from '../hub/discovery';
import { safeTimingEqual } from './http-guards';

/** R3n D1: a window session lasts about a working day. */
export const BROWSER_SESSION_TTL_MS = 12 * 60 * 60 * 1000;

export function parseCookies(cookieHeader: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!cookieHeader) return out;
  for (const part of cookieHeader.split(';')) {
    const idx = part.indexOf('=');
    if (idx === -1) continue;
    const k = part.slice(0, idx).trim();
    const v = part.slice(idx + 1).trim();
    if (k) {
      try {
        out[k] = decodeURIComponent(v);
      } catch {
        // Ignore invalid cookie encoding.
      }
    }
  }
  return out;
}

const MAX_BROWSER_SESSIONS = 32;
const MAX_LAUNCH_TOKENS = 16;

export type LaunchTokenResult = 'ok' | 'used' | 'expired' | 'unknown' | 'malformed';

export const hashSession = (id: string) => crypto.createHash('sha256').update(id).digest('hex');

export interface BrowserSessionsOptions {
  stateDir: string;
  getPort: () => number;
  /** Real path of the hub's workspace; sessions are bound to it (R3o B6). */
  realWorkspaceDir: string;
  persistBrowserSessions: boolean;
  browserSessionTtlMs: number;
  launchTokenTtlMs: number;
  /** The hub's write token (shared with the MCP client). */
  sessionToken: string;
}

export type BrowserSessions = ReturnType<typeof createBrowserSessions>;

/**
 * The cookie carries a random browser-session id, never the write token: a cookie on 127.0.0.1 is sent
 * to every loopback port, so whoever receives it may at most read (GET) or ask bootstrap for the token
 * (which also needs an exact Origin). The id is refused as X-LexDocx-Token / Bearer.
 * R3n D1: the hub keeps only the SHA-256 hash of each session id with its expiry; with `persistBrowserSessions` they
 * are also written (0600) to the state directory, so a restarted hub on the same port accepts the window's cookie.
 */
export function createBrowserSessions(options: BrowserSessionsOptions) {
  const { stateDir, getPort, realWorkspaceDir, persistBrowserSessions, browserSessionTtlMs, launchTokenTtlMs, sessionToken } = options;
  const cookieName = () => `lex_docx_session_${getPort()}`;
  const sessionsFile = () => path.join(stateDir, `browser-sessions-${getPort()}.json`);
  // R3o B6: each persisted session belongs to the workspace (case folder) it was issued for, named by the SHA-256 of
  // the workspace's real path; a hub restarted over another workspace refuses it (401) and the window needs a new link.
  const workspaceKey = crypto.createHash('sha256').update(`lexdocx-workspace\0${realWorkspaceDir}`).digest('hex');
  let browserSessions: Map<string, number> | null = null;
  let browserSessionsPort = -1;
  const liveSessions = (): Map<string, number> => {
    const now = Date.now();
    const PORT = getPort();
    if (!browserSessions || browserSessionsPort !== PORT) {
      browserSessions = new Map();
      browserSessionsPort = PORT;
      if (persistBrowserSessions && PORT > 0) {
        try {
          const stored = JSON.parse(fs.readFileSync(sessionsFile(), 'utf8')) as { sessions?: Array<{ hash?: unknown; expires?: unknown; workspace?: unknown }> };
          for (const entry of stored.sessions ?? []) {
            // R3o B6: a session of another workspace (or one stored without a workspace) is not this hub's.
            if (entry.workspace !== workspaceKey) continue;
            if (typeof entry.hash === 'string' && /^[0-9a-f]{64}$/.test(entry.hash) && typeof entry.expires === 'number') browserSessions.set(entry.hash, entry.expires);
          }
        } catch {
          // No file yet (or unreadable): no stored sessions.
        }
      }
    }
    for (const [hash, expires] of browserSessions) if (expires <= now) browserSessions.delete(hash);
    return browserSessions;
  };
  const storeSessions = (sessions: Map<string, number>) => {
    if (!persistBrowserSessions || getPort() <= 0) return;
    try {
      ensureStateDir(stateDir);
      const target = sessionsFile();
      const tmp = `${target}.tmp.${process.pid}`;
      fs.writeFileSync(tmp, JSON.stringify({ sessions: [...sessions].map(([hash, expires]) => ({ hash, expires, workspace: workspaceKey })) }), { mode: 0o600 });
      if (process.platform !== 'win32') fs.chmodSync(tmp, 0o600);
      fs.renameSync(tmp, target);
    } catch (error) {
      console.error(`[TropWord Hub] Nie zapisano sesji okna w ${stateDir} (po restarcie huba okno poprosi o nowy adres): ${error instanceof Error ? error.message : error}`);
    }
  };
  const newBrowserSession = (): string => {
    const sessions = liveSessions();
    while (sessions.size >= MAX_BROWSER_SESSIONS) sessions.delete(sessions.keys().next().value as string);
    const id = crypto.randomBytes(32).toString('hex');
    sessions.set(hashSession(id), Date.now() + browserSessionTtlMs);
    storeSessions(sessions);
    return id;
  };
  const setSessionCookie = (res: express.Response, id: string) => {
    res.setHeader('Set-Cookie', `${cookieName()}=${encodeURIComponent(id)}; Path=/; HttpOnly; SameSite=Strict`);
    res.setHeader('Cache-Control', 'no-store');
  };
  /** Returns the valid browser-session id carried by the request cookie, or undefined. */
  const cookieSession = (headers: http.IncomingHttpHeaders): string | undefined => {
    const supplied = parseCookies(headers.cookie)[cookieName()] || '';
    if (!supplied) return undefined;
    const hash = hashSession(supplied);
    let found = false;
    for (const stored of liveSessions().keys()) if (safeTimingEqual(hash, stored)) found = true;
    return found ? supplied : undefined;
  };

  // One-time launch tokens (PRD §5, BEZ-03): the hub prints http://127.0.0.1:<port>/#token=<launch token>;
  // the page exchanges it once for the HttpOnly session cookie. The session token itself is never
  // accepted here and is never handed out on the strength of an Origin header.
  const launchTokens = new Map<string, number>();
  // Why a token no longer works, for the window's error screen and the log: hashes only, newest MAX_LAUNCH_TOKENS.
  const deadTokens = new Map<string, 'used' | 'expired'>();
  const retireToken = (value: string, why: 'used' | 'expired') => {
    launchTokens.delete(value);
    while (deadTokens.size >= MAX_LAUNCH_TOKENS) deadTokens.delete(deadTokens.keys().next().value as string);
    deadTokens.set(hashSession(value), why);
  };
  const issueLaunchToken = (): string => {
    const now = Date.now();
    for (const [value, expires] of launchTokens) if (expires <= now) retireToken(value, 'expired');
    while (launchTokens.size >= MAX_LAUNCH_TOKENS) launchTokens.delete(launchTokens.keys().next().value as string);
    const value = crypto.randomBytes(32).toString('hex');
    launchTokens.set(value, now + launchTokenTtlMs);
    return value;
  };
  const consumeLaunchToken = (supplied: string): LaunchTokenResult => {
    if (!/^[0-9a-f]{64}$/i.test(supplied)) return 'malformed';
    let matched: string | undefined;
    for (const value of launchTokens.keys()) if (safeTimingEqual(supplied, value)) matched = value;
    if (matched === undefined) return deadTokens.get(hashSession(supplied)) ?? 'unknown';
    const live = launchTokens.get(matched)! > Date.now();
    retireToken(matched, live ? 'used' : 'expired');
    return live ? 'ok' : 'expired';
  };

  // Session verification middleware (PRD review pkt 11):
  // - All HTTP mutations (POST/PUT/PATCH/DELETE) REQUIRE explicit X-LexDocx-Token header
  //   (cookie alone is NEVER accepted on mutations to prevent cross-port 127.0.0.1 cookie CSRF).
  // - GET requests (e.g. file downloads via <a download>) accept header token OR a port-scoped browser-session cookie.
  const requireAuth: express.RequestHandler = (req, res, next) => {
    const headerToken =
      typeof req.headers['x-lexdocx-token'] === 'string'
        ? req.headers['x-lexdocx-token'].trim()
        : '';
    const authHeader = req.headers.authorization;
    const bearer = authHeader?.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';

    const validHeader = headerToken.length > 0 && safeTimingEqual(headerToken, sessionToken);
    const validBearer = bearer.length > 0 && safeTimingEqual(bearer, sessionToken);
    const validCookie = cookieSession(req.headers) !== undefined;

    const isMutation = !['GET', 'HEAD', 'OPTIONS'].includes(req.method.toUpperCase());
    if (isMutation) {
      if (!validHeader) {
        res.status(401).json({
          error:
            'Wymagany prawidłowy nagłówek X-LexDocx-Token dla operacji zapisu.',
        });
        return;
      }
      // R3o S5: a window's write carries its session cookie; once that session has expired (or is unknown to this
      // hub) the window's write is refused, although the write token (the hub's, shared with the MCP client) is valid.
      if ((parseCookies(req.headers.cookie)[cookieName()] || '') && !validCookie) {
        res.status(401).json({
          error: 'Sesja okna TropWord wygasła; zapis odrzucono. Poproś asystenta AI o ponowne otwarcie dokumentu albo otwórz nowy adres z #token=… (polecenie „tropword --print-url”).',
        });
        return;
      }
      next();
      return;
    }

    if (!validHeader && !validBearer && !validCookie) {
      res.status(401).json({ error: 'Wymagana autoryzacja sesji lokalnego Huba MCP.' });
      return;
    }
    next();
  };

  return { cookieName, liveSessions, newBrowserSession, setSessionCookie, cookieSession, issueLaunchToken, consumeLaunchToken, requireAuth };
}
