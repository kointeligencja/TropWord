/**
 * Idle-safe Claude Code (CLI) Stop-hook wakeup for "Zadania dla Asystenta".
 *
 * `tropword --claude-stop-hook` is registered as a Claude Code `Stop` hook with `async: true` and
 * `asyncRewake: true`. After every finished turn Claude Code launches it in the background; it parks
 * one zero-CPU long-poll request against the local Hub and exits:
 * - code `2` with a compact, privacy-safe pointer on `stderr` when the lawyer clicks "Wyślij do Asystenta"
 *   (Claude Code wakes the idle session with that pointer);
 * - code `0` with empty `stderr` on timeout, signal, duplicate singleton, or when the Hub is down.
 *
 * Security & privacy invariants:
 * - Localhost / same-user only; never writes to `X.asystent.session.json` or any `.docx`/`.pdf`.
 * - Lock and `lastSeq` state live ONLY in the Hub's 0700 state directory (`ensureStateDir()`, files 0600).
 * - The pointer NEVER carries private task text, contract quotes, or internal `li_` ids.
 * - Never bails on `stop_hook_active: true` (Turn 2 after a wakeup sets it and must re-arm for click #2).
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import type { TaskDispatchEvent } from '../core/types';
import { ensureStateDir, hubStateDir, listHubDescriptors, type HubDescriptor } from './discovery';
import { formatT3DispatchPointer } from './t3-thread-bridge';

export const DEFAULT_CLAUDE_HOOK_TIMEOUT_SEC = 1740;
/** A lock older than timeoutSec + this grace window is considered stale even when its PID is still alive. */
export const CLAUDE_HOOK_LOCK_STALE_GRACE_SEC = 120;
export const CLAUDE_HOOK_STDIN_TIMEOUT_MS = 500;
export const CLAUDE_HOOK_CLIENT = 'claude-code' as const;

export interface ClaudeHookLockInfo {
  pid: number;
  port: number;
  sessionIdHash: string;
  /** Milliseconds since epoch (Date.now()). */
  startedAt: number;
}

export interface ClaudeHookSeqState {
  lastSeq: number;
  port: number;
  hubStartedAt?: string;
  updatedAt: string;
}

export interface ParsedClaudeStopHookInput {
  sessionId: string;
  stopHookActive: boolean;
}

export interface ClaudeStopHookOptions {
  /** Hub port from `--port`; omitted means any healthy Hub in the state directory. */
  port?: number;
  /** Long-poll timeout in seconds (`--timeout`, default 1740 = 29 min). */
  timeoutSec?: number;
  /** Override the state directory (tests); default `hubStateDir()`. */
  stateDir?: string;
  /** Input stream with Claude Code's Stop hook JSON; default `process.stdin`. */
  stdin?: NodeJS.ReadableStream;
  /** Injectable fetch (tests). */
  fetchImpl?: typeof fetch;
  /** Extra abort signal (tests / embeddings). */
  signal?: AbortSignal;
  stdinTimeoutMs?: number;
  now?: () => number;
}

export type ClaudeStopHookReason = 'woke' | 'timeout' | 'aborted' | 'duplicate' | 'hub-down' | 'error';

export interface ClaudeStopHookOutcome {
  exitCode: 0 | 2;
  /** Pointer for `stderr` on wakeup; empty string on every silent exit. */
  stderr: string;
  reason: ClaudeStopHookReason;
  dispatchSeq?: number;
}

/** Parses the Stop hook JSON leniently; missing/invalid input falls back to session `default`. */
export function parseClaudeStopHookInput(rawText: string): ParsedClaudeStopHookInput {
  let parsed: unknown = null;
  try {
    parsed = JSON.parse(rawText);
  } catch {
    parsed = null;
  }
  const obj = parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? (parsed as Record<string, unknown>) : {};
  const sessionId =
    typeof obj.session_id === 'string' && obj.session_id.trim().length > 0 ? obj.session_id.trim() : 'default';
  // `stop_hook_active` is deliberately read only for diagnostics/tests: it NEVER prevents arming.
  return { sessionId, stopHookActive: obj.stop_hook_active === true };
}

/**
 * Reads Claude Code Stop-hook JSON from stdin with a short timeout (so an open pipe/TTY can never hang
 * the hook). Tolerates empty input and never throws.
 */
export function readClaudeStopHookStdin(
  stdin: NodeJS.ReadableStream = process.stdin,
  options: { timeoutMs?: number; signal?: AbortSignal } = {},
): Promise<string> {
  const timeoutMs = Math.max(1, options.timeoutMs ?? CLAUDE_HOOK_STDIN_TIMEOUT_MS);
  return new Promise<string>((resolve) => {
    let settled = false;
    let data = '';
    const cleanup = () => {
      clearTimeout(timer);
      stdin.off('data', onData);
      stdin.off('end', finish);
      stdin.off('error', finish);
      options.signal?.removeEventListener('abort', finish);
      try {
        (stdin as NodeJS.ReadableStream & { pause?: () => void }).pause?.();
      } catch {
        // Best effort: stdin may already be closed.
      }
    };
    const finish = () => {
      if (settled) return;
      settled = true;
      cleanup();
      resolve(data);
    };
    const onData = (chunk: Buffer | string) => {
      if (data.length >= 64_000) return;
      data += typeof chunk === 'string' ? chunk : chunk.toString('utf8');
      if (data.length > 64_000) data = data.slice(0, 64_000);
    };
    const timer = setTimeout(finish, timeoutMs);
    timer.unref?.();
    if (options.signal?.aborted) {
      finish();
      return;
    }
    options.signal?.addEventListener('abort', finish, { once: true });
    stdin.on('data', onData);
    stdin.once('end', finish);
    stdin.once('error', finish);
    try {
      (stdin as NodeJS.ReadableStream & { resume?: () => void }).resume?.();
    } catch {
      // Ignore resume errors; timeout still guarantees settlement.
    }
  });
}

/** `sha256(port + ':' + sessionId).slice(0, 16)` used in the per-session state file names. */
export function claudeHookSessionHash(port: number, sessionId: string): string {
  return crypto.createHash('sha256').update(`${port}:${sessionId}`, 'utf8').digest('hex').slice(0, 16);
}

export function claudeHookLockPath(stateDir: string, port: number, sessionId: string): string {
  return path.join(stateDir, `claude-hook-${claudeHookSessionHash(port, sessionId)}.lock`);
}

export function claudeHookSeqPath(stateDir: string, port: number, sessionId: string): string {
  return path.join(stateDir, `claude-hook-seq-${claudeHookSessionHash(port, sessionId)}.json`);
}

function isPidAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === 'EPERM';
  }
}

function readClaudeHookLockFile(filePath: string): ClaudeHookLockInfo | null {
  try {
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8')) as Partial<ClaudeHookLockInfo>;
    if (
      !parsed ||
      typeof parsed !== 'object' ||
      !Number.isInteger(parsed.pid) ||
      (parsed.pid as number) <= 0 ||
      !Number.isInteger(parsed.port) ||
      (parsed.port as number) <= 0 ||
      typeof parsed.sessionIdHash !== 'string' ||
      typeof parsed.startedAt !== 'number' ||
      !Number.isFinite(parsed.startedAt)
    ) {
      return null;
    }
    return {
      pid: parsed.pid as number,
      port: parsed.port as number,
      sessionIdHash: parsed.sessionIdHash,
      startedAt: parsed.startedAt,
    };
  } catch {
    return null;
  }
}

function writeStateFileAtomic(filePath: string, payload: unknown): void {
  ensureStateDir(path.dirname(filePath));
  const tmp = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(payload, null, 2), { mode: 0o600 });
  if (process.platform !== 'win32') {
    try {
      fs.chmodSync(tmp, 0o600);
    } catch {
      // Best effort.
    }
  }
  fs.renameSync(tmp, filePath);
}

/**
 * Acquires the per-(session_id, port) singleton lock atomically (`wx`). Returns `acquired: false` when
 * another live, non-stale process owns it (the caller must exit 0 silently). A lock owned by a dead
 * PID or older than `timeoutSec + 120 s` is stale: it is removed and acquisition is retried once.
 */
export function tryAcquireClaudeHookLock(input: {
  stateDir: string;
  port: number;
  sessionId: string;
  timeoutSec?: number;
  now?: () => number;
}):
  | { acquired: true; path: string; lock: ClaudeHookLockInfo }
  | { acquired: false; path: string; holder?: ClaudeHookLockInfo } {
  const stateDir = input.stateDir;
  const port = input.port;
  const sessionIdHash = claudeHookSessionHash(port, input.sessionId);
  const lockPath = claudeHookLockPath(stateDir, port, input.sessionId);
  const nowMs = (input.now ?? Date.now)();
  const timeoutSec = input.timeoutSec ?? DEFAULT_CLAUDE_HOOK_TIMEOUT_SEC;
  const staleAfterMs = (timeoutSec + CLAUDE_HOOK_LOCK_STALE_GRACE_SEC) * 1000;
  const lock: ClaudeHookLockInfo = { pid: process.pid, port, sessionIdHash, startedAt: nowMs };

  const create = () => {
    ensureStateDir(stateDir);
    fs.writeFileSync(lockPath, JSON.stringify(lock), { flag: 'wx', mode: 0o600 });
    if (process.platform !== 'win32') {
      try {
        fs.chmodSync(lockPath, 0o600);
      } catch {
        // Best effort.
      }
    }
  };

  try {
    create();
    return { acquired: true, path: lockPath, lock };
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
  }

  const existing = readClaudeHookLockFile(lockPath);
  const isActive =
    existing !== null &&
    isPidAlive(existing.pid) &&
    nowMs - existing.startedAt < staleAfterMs;
  if (isActive && existing) {
    return { acquired: false, path: lockPath, holder: existing };
  }

  // Dead PID, stale timestamp, or unreadable lock: remove it only if it is still the same content, then
  // retry acquisition exactly once (a racing hook may have taken it in the meantime).
  try {
    const recheck = readClaudeHookLockFile(lockPath);
    if (JSON.stringify(recheck) === JSON.stringify(existing)) {
      fs.unlinkSync(lockPath);
    }
  } catch {
    // Already gone or not removable; the retry decides.
  }
  try {
    create();
    return { acquired: true, path: lockPath, lock };
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'EEXIST') {
      const holder = readClaudeHookLockFile(lockPath);
      return { acquired: false, path: lockPath, ...(holder ? { holder } : {}) };
    }
    throw error;
  }
}

/** Releases the lock ONLY when it is still owned by this process (never removes another hook's lock). */
export function releaseClaudeHookLock(stateDir: string, port: number, sessionId: string): boolean {
  const lockPath = claudeHookLockPath(stateDir, port, sessionId);
  const existing = readClaudeHookLockFile(lockPath);
  if (!existing || existing.pid !== process.pid) return false;
  try {
    fs.unlinkSync(lockPath);
    return true;
  } catch {
    return false;
  }
}

function hasSafePermissions(filePath: string): boolean {
  if (process.platform === 'win32') return true;
  try {
    const st = fs.statSync(filePath);
    return st.isFile() && (st.mode & 0o077) === 0;
  } catch {
    return false;
  }
}

/** Reads the per-session `lastSeq` state (`null` when missing, invalid, unsafe, or first run). */
export function readClaudeHookSeq(
  stateDir: string,
  port: number,
  sessionId: string,
): ClaudeHookSeqState | null {
  const filePath = claudeHookSeqPath(stateDir, port, sessionId);
  if (!hasSafePermissions(filePath)) return null;
  try {
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8')) as Partial<ClaudeHookSeqState>;
    if (
      !parsed ||
      typeof parsed !== 'object' ||
      !Number.isInteger(parsed.lastSeq) ||
      (parsed.lastSeq as number) < 0 ||
      parsed.port !== port ||
      typeof parsed.updatedAt !== 'string'
    ) {
      return null;
    }
    const hubStartedAt = typeof parsed.hubStartedAt === 'string' && parsed.hubStartedAt.length > 0
      ? parsed.hubStartedAt
      : undefined;
    return {
      lastSeq: parsed.lastSeq as number,
      port,
      ...(hubStartedAt ? { hubStartedAt } : {}),
      updatedAt: parsed.updatedAt,
    };
  } catch {
    return null;
  }
}

/** Persists `lastSeq` atomically (0600) in the state directory; called only right before waking Claude. */
export function writeClaudeHookSeq(
  stateDir: string,
  port: number,
  sessionId: string,
  lastSeq: number,
  hubStartedAt?: string,
): string {
  const filePath = claudeHookSeqPath(stateDir, port, sessionId);
  const state: ClaudeHookSeqState = {
    lastSeq,
    port,
    ...(hubStartedAt ? { hubStartedAt } : {}),
    updatedAt: new Date().toISOString(),
  };
  writeStateFileAtomic(filePath, state);
  return filePath;
}

export function formatClaudeHookPointer(event: TaskDispatchEvent): string {
  // Reuses the privacy-safe T3 pointer: dispatch #, fileName, docId and task #seqs only — no task text,
  // no contract quotes and no `li_` ids.
  return formatT3DispatchPointer(event);
}

function isTaskDispatchEvent(value: unknown): value is TaskDispatchEvent {
  if (!value || typeof value !== 'object') return false;
  const v = value as Partial<TaskDispatchEvent>;
  return (
    typeof v.dispatchSeq === 'number' &&
    Number.isInteger(v.dispatchSeq) &&
    v.dispatchSeq >= 0 &&
    typeof v.docId === 'string' &&
    v.docId.length > 0 &&
    typeof v.fileName === 'string' &&
    Array.isArray(v.tasks) &&
    v.tasks.every((task) => !!task && typeof task === 'object' && typeof (task as { seq?: unknown }).seq === 'number')
  );
}

async function isHubHealthy(
  hub: HubDescriptor,
  fetchImpl: typeof fetch,
  signal?: AbortSignal,
): Promise<boolean> {
  const ac = new AbortController();
  const timer = setTimeout(() => ac.abort(), 1500);
  timer.unref?.();
  const onAbort = () => ac.abort();
  if (signal) {
    if (signal.aborted) {
      clearTimeout(timer);
      return false;
    }
    signal.addEventListener('abort', onAbort, { once: true });
  }
  try {
    const host = hub.host === '::1' ? '[::1]' : hub.host || '127.0.0.1';
    const response = await fetchImpl(`http://${host}:${hub.port}/api/health`, { signal: ac.signal });
    const body = (await response.json().catch(() => null)) as { service?: unknown } | null;
    return response.ok && body?.service === 'lex-docx-mcp-hub';
  } catch {
    return false;
  } finally {
    clearTimeout(timer);
    signal?.removeEventListener('abort', onAbort);
  }
}

/** Discovers a healthy Hub in the state directory, optionally restricted to the target `--port`. */
async function findHealthyHub(
  stateDir: string,
  port: number | undefined,
  fetchImpl: typeof fetch,
  signal?: AbortSignal,
): Promise<HubDescriptor | null> {
  for (const descriptor of listHubDescriptors(stateDir)) {
    if (port !== undefined && descriptor.port !== port) continue;
    if (signal?.aborted) return null;
    if (await isHubHealthy(descriptor, fetchImpl, signal)) return descriptor;
  }
  return null;
}

/**
 * Runs the Claude Code Stop hook. Never throws and never writes to stderr by itself: it returns the
 * pointer (if any) and the exit code for the CLI wrapper to emit.
 */
export async function runClaudeStopHook(options: ClaudeStopHookOptions = {}): Promise<ClaudeStopHookOutcome> {
  const fetchImpl = options.fetchImpl ?? fetch;
  const now = options.now ?? Date.now;
  const stateDir = options.stateDir ?? hubStateDir();
  const timeoutSec =
    typeof options.timeoutSec === 'number' && Number.isFinite(options.timeoutSec) && options.timeoutSec > 0
      ? options.timeoutSec
      : DEFAULT_CLAUDE_HOOK_TIMEOUT_SEC;

  const ac = new AbortController();
  let abortedBySignal = false;
  const abort = () => {
    if (ac.signal.aborted) return;
    abortedBySignal = true;
    ac.abort();
  };
  const onSigint = () => abort();
  const onSigterm = () => abort();
  const onExternalAbort = () => abort();
  process.once('SIGINT', onSigint);
  process.once('SIGTERM', onSigterm);
  if (options.signal) {
    if (options.signal.aborted) abort();
    else options.signal.addEventListener('abort', onExternalAbort, { once: true });
  }

  let lockHeld: { port: number; sessionId: string } | null = null;
  const releaseOwnedLock = () => {
    if (!lockHeld) return;
    const held = lockHeld;
    lockHeld = null;
    releaseClaudeHookLock(stateDir, held.port, held.sessionId);
  };
  const onProcessExit = () => releaseOwnedLock();
  process.once('exit', onProcessExit);

  try {
    const raw = await readClaudeStopHookStdin(options.stdin ?? process.stdin, {
      timeoutMs: options.stdinTimeoutMs ?? CLAUDE_HOOK_STDIN_TIMEOUT_MS,
      signal: ac.signal,
    });
    if (abortedBySignal) return { exitCode: 0, stderr: '', reason: 'aborted' };
    const parsed = parseClaudeStopHookInput(raw);

    const hub = await findHealthyHub(stateDir, options.port, fetchImpl, ac.signal);
    if (abortedBySignal) return { exitCode: 0, stderr: '', reason: 'aborted' };
    if (!hub) return { exitCode: 0, stderr: '', reason: 'hub-down' };

    const port = hub.port;
    ensureStateDir(stateDir);
    const lock = tryAcquireClaudeHookLock({
      stateDir,
      port,
      sessionId: parsed.sessionId,
      timeoutSec,
      now,
    });
    if (!lock.acquired) return { exitCode: 0, stderr: '', reason: 'duplicate' };
    lockHeld = { port, sessionId: parsed.sessionId };

    const savedSeq = readClaudeHookSeq(stateDir, port, parsed.sessionId);
    // First run for this session: no afterSeq so old historical dispatches are never replayed.
    // Re-arm after wakeup: pass lastSeq so a click made while Claude was busy wakes immediately.
    // Hub restart (descriptor startedAt changed): start again from 0 so the new Hub's dispatches wake.
    let afterSeq: number | undefined;
    if (savedSeq) {
      afterSeq = savedSeq.hubStartedAt && savedSeq.hubStartedAt !== hub.startedAt ? 0 : savedSeq.lastSeq;
    }

    const deadline = now() + timeoutSec * 1000;
    while (!abortedBySignal) {
      const remainingMs = deadline - now();
      if (remainingMs <= 0) return { exitCode: 0, stderr: '', reason: 'timeout' };

      const params = new URLSearchParams({
        client: CLAUDE_HOOK_CLIENT,
        timeoutMs: String(Math.max(100, Math.min(Math.ceil(remainingMs), 3_600_000))),
      });
      if (typeof afterSeq === 'number') params.set('afterSeq', String(afterSeq));

      let timedOut = false;
      const requestAc = new AbortController();
      const onParentAbort = () => requestAc.abort();
      if (ac.signal.aborted) requestAc.abort();
      else ac.signal.addEventListener('abort', onParentAbort, { once: true });
      const requestTimer = setTimeout(() => {
        timedOut = true;
        requestAc.abort();
      }, Math.max(1, remainingMs));
      requestTimer.unref?.();

      let response: Response;
      try {
        const host = hub.host === '::1' ? '[::1]' : hub.host || '127.0.0.1';
        response = await fetchImpl(`http://${host}:${hub.port}/api/instructions/wait?${params.toString()}`, {
          headers: {
            Authorization: `Bearer ${hub.token}`,
            'X-LexDocx-Token': hub.token,
          },
          signal: requestAc.signal,
        });
      } catch {
        if (abortedBySignal) return { exitCode: 0, stderr: '', reason: 'aborted' };
        if (timedOut) return { exitCode: 0, stderr: '', reason: 'timeout' };
        // Connection refused / reset (e.g. Hub stopped): fast silent exit 0.
        return { exitCode: 0, stderr: '', reason: 'hub-down' };
      } finally {
        clearTimeout(requestTimer);
        ac.signal.removeEventListener('abort', onParentAbort);
      }

      if (abortedBySignal) return { exitCode: 0, stderr: '', reason: 'aborted' };
      if (!response.ok) {
        // 401 (new Hub token/restart), 404 (older Hub without the route), etc.: silent exit 0.
        return { exitCode: 0, stderr: '', reason: 'hub-down' };
      }

      const body = (await response.json().catch(() => null)) as {
        ok?: boolean;
        event?: unknown;
        timeout?: unknown;
        timedOut?: unknown;
        lastDispatchSeq?: unknown;
      } | null;
      if (!body || typeof body !== 'object') {
        return { exitCode: 0, stderr: '', reason: 'error' };
      }

      if (isTaskDispatchEvent(body.event)) {
        const event = body.event;
        try {
          writeClaudeHookSeq(stateDir, port, parsed.sessionId, event.dispatchSeq, hub.startedAt);
        } catch {
          // Never lose a wakeup because of a state write problem; the lock still prevents duplicates.
        }
        return {
          exitCode: 2,
          stderr: formatClaudeHookPointer(event),
          reason: 'woke',
          dispatchSeq: event.dispatchSeq,
        };
      }

      if (body.timeout === true || body.timedOut === true) {
        // A server-side early timeout (e.g. clamped request): keep waiting only if time remains.
        if (now() >= deadline) return { exitCode: 0, stderr: '', reason: 'timeout' };
        continue;
      }

      return { exitCode: 0, stderr: '', reason: 'error' };
    }
    return { exitCode: 0, stderr: '', reason: abortedBySignal ? 'aborted' : 'timeout' };
  } catch {
    return { exitCode: 0, stderr: '', reason: 'error' };
  } finally {
    releaseOwnedLock();
    process.off('exit', onProcessExit);
    process.off('SIGINT', onSigint);
    process.off('SIGTERM', onSigterm);
    options.signal?.removeEventListener('abort', onExternalAbort);
  }
}
