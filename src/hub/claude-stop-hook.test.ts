/**
 * Idle-safe Claude Code (CLI) Stop-hook wakeup (`tropword --claude-stop-hook`) tests:
 * - stdin parsing (missing/invalid session fallback, `stop_hook_active` ignored)
 * - per-(session_id, port) singleton lock (0600, duplicate silent exit 0, dead-PID stale cleanup)
 * - per-session `lastSeq` persistence (0600) + busy-gap `afterSeq` replay
 * - fast silent exit 0 when the Hub is down or rejects the token (401)
 * - real Hub round-trip: `claudeHookConnected`, dispatch -> exit 2 + privacy-safe pointer on stderr,
 *   timeout and SIGTERM -> exit 0 silently and drop `claudeHookConnected`
 * - Hub restart (dispatchSeq reset) with stale higher `lastSeq` does not stall the hook
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import type { AddressInfo } from 'node:net';
import { LexDocxHubService } from './hub-service';
import { writeHubDescriptor } from './discovery';
import { createServer } from '../../server';
import {
  claudeHookLockPath,
  claudeHookSeqPath,
  claudeHookSessionHash,
  parseClaudeStopHookInput,
  readClaudeHookSeq,
  releaseClaudeHookLock,
  tryAcquireClaudeHookLock,
  writeClaudeHookSeq,
} from './claude-stop-hook';
import type { DocumentSnapshot } from '../core/types';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const FIXTURES = path.join(REPO_ROOT, 'tests/fixtures/edytor');
const MCP_BIN = path.join(REPO_ROOT, 'bin/lex-docx-mcp.mjs');

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

async function waitFor<T>(
  check: () => Promise<T | undefined | false | null> | T | undefined | false | null,
  label: string,
  timeoutMs = 15_000,
): Promise<T> {
  const deadline = Date.now() + timeoutMs;
  let lastError: unknown;
  while (Date.now() < deadline) {
    try {
      const value = await check();
      if (value) return value;
    } catch (error) {
      lastError = error;
    }
    await sleep(80);
  }
  throw new Error(`Timed out waiting for ${label}${lastError ? `: ${String(lastError)}` : ''}`);
}

interface HookRunResult {
  code: number | null;
  signal: NodeJS.Signals | null;
  stdout: string;
  stderr: string;
}

interface SpawnedHook {
  child: ChildProcessWithoutNullStreams;
  done: Promise<HookRunResult>;
  stderr: () => string;
  stdout: () => string;
}

function spawnStopHook(
  port: number,
  stateDir: string,
  stdinPayload: unknown,
  extraArgs: string[] = [],
): SpawnedHook {
  const child = spawn(
    process.execPath,
    [MCP_BIN, '--claude-stop-hook', '--port', String(port), ...extraArgs],
    {
      cwd: REPO_ROOT,
      env: { ...process.env, LEX_HUB_STATE_DIR: stateDir, LEX_NO_PREBUILT: '1' },
      stdio: ['pipe', 'pipe', 'pipe'],
    },
  ) as ChildProcessWithoutNullStreams;
  let stdout = '';
  let stderr = '';
  child.stdout.on('data', (chunk) => {
    stdout += chunk.toString('utf8');
  });
  child.stderr.on('data', (chunk) => {
    stderr += chunk.toString('utf8');
  });
  child.stdin.on('error', () => {
    // Child may exit before reading all of stdin (duplicate singleton / Hub down).
  });
  child.stdin.end(JSON.stringify(stdinPayload));
  const done = new Promise<HookRunResult>((resolve) => {
    child.once('exit', (code, signal) => resolve({ code, signal, stdout, stderr }));
  });
  return { child, done, stderr: () => stderr, stdout: () => stdout };
}

function killAndWaitChild(hook: SpawnedHook, signal: NodeJS.Signals = 'SIGTERM'): Promise<HookRunResult> {
  try {
    hook.child.kill(signal);
  } catch {
    // Already exited.
  }
  return hook.done;
}

interface TestHub {
  origin: string;
  port: number;
  token: string;
  stateDir: string;
  workspaceDir: string;
  srv: Awaited<ReturnType<typeof createServer>>;
}

async function startTestHub(t: TestContext, prefix: string): Promise<TestHub> {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
  const stateDir = path.join(root, 'state');
  fs.mkdirSync(stateDir, { recursive: true, mode: 0o700 });
  const workspaceDir = path.join(root, 'ws');
  fs.mkdirSync(workspaceDir, { recursive: true });
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(workspaceDir, 'Umowa.docx'));
  const token = 'd'.repeat(64);
  const srv = await createServer({
    workspace: workspaceDir,
    port: 0,
    author: 'r.pr. Jan Testowy',
    token,
    stateDir,
    serveUi: false,
  });
  const { port } = srv.server.address() as AddressInfo;
  writeHubDescriptor(
    {
      port,
      host: '127.0.0.1',
      pid: process.pid,
      workspace: fs.realpathSync(workspaceDir),
      token,
      author: 'r.pr. Jan Testowy',
      startedAt: new Date().toISOString(),
    },
    stateDir,
  );
  t.after(async () => {
    await srv.close();
    fs.rmSync(root, { recursive: true, force: true });
  });
  return { origin: `http://127.0.0.1:${port}`, port, token, stateDir, workspaceDir, srv };
}

async function getListeners(hub: TestHub): Promise<{
  listenerCount: number;
  waitForTasksCount: number;
  t3Bound: boolean;
  claudeHookConnected: boolean;
  claudeHookListenerCount: number;
  lastDispatchSeq: number;
}> {
  const res = await fetch(`${hub.origin}/api/instructions/listeners`, {
    headers: { 'X-LexDocx-Token': hub.token },
  });
  assert.equal(res.status, 200);
  return (await res.json()) as Awaited<ReturnType<typeof getListeners>>;
}

async function openAndCreateTask(
  hub: TestHub,
  instructionText: string,
): Promise<{ docId: string; taskId: string; quote: string }> {
  const headers = { 'X-LexDocx-Token': hub.token, 'Content-Type': 'application/json' };
  const opened = (await (
    await fetch(`${hub.origin}/api/documents/open`, {
      method: 'POST',
      headers,
      body: JSON.stringify({ filePath: 'Umowa.docx' }),
    })
  ).json()) as { docId: string; snapshot: DocumentSnapshot };
  const p2 = opened.snapshot.anchors.find((anchor) => anchor.anchorId === 'p_002')!;
  const quote = p2.visibleText.slice(0, 20);
  const created = (await (
    await fetch(`${hub.origin}/api/documents/${opened.docId}/instructions`, {
      method: 'POST',
      headers,
      body: JSON.stringify({
        instruction: instructionText,
        anchor: { stableIds: [p2.stableId!], quote },
      }),
    })
  ).json()) as { task: { id: string } };
  return { docId: opened.docId, taskId: created.task.id, quote };
}

async function dispatchTasks(hub: TestHub, docId: string): Promise<{ dispatchSeq: number; deliveredCount: number }> {
  const res = await fetch(`${hub.origin}/api/documents/${docId}/instructions/dispatch`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'X-LexDocx-Token': hub.token },
    body: JSON.stringify({ mode: 'manual' }),
  });
  assert.equal(res.status, 200);
  return (await res.json()) as { dispatchSeq: number; deliveredCount: number };
}

test('Claude stop hook helpers: stdin parsing, lock singleton/staleness, 0600 seq state', () => {
  assert.deepEqual(parseClaudeStopHookInput(''), { sessionId: 'default', stopHookActive: false });
  assert.deepEqual(parseClaudeStopHookInput('not-json'), { sessionId: 'default', stopHookActive: false });
  assert.deepEqual(parseClaudeStopHookInput(JSON.stringify({ session_id: '  sess-1  ', stop_hook_active: true })), {
    sessionId: 'sess-1',
    stopHookActive: true,
  });

  const hash = claudeHookSessionHash(45001, 'sess-1');
  assert.match(hash, /^[a-f0-9]{16}$/);
  assert.equal(claudeHookLockPath('/state', 45001, 'sess-1'), `/state/claude-hook-${hash}.lock`);
  assert.equal(claudeHookSeqPath('/state', 45001, 'sess-1'), `/state/claude-hook-seq-${hash}.json`);

  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-claude-hook-unit-'));
  try {
    const port = 45001;
    const first = tryAcquireClaudeHookLock({ stateDir, port, sessionId: 'sess-1', timeoutSec: 10 });
    assert.equal(first.acquired, true);
    const lockFile = claudeHookLockPath(stateDir, port, 'sess-1');
    assert.equal(fs.existsSync(lockFile), true);
    assert.equal(fs.statSync(lockFile).mode & 0o777, 0o600);
    const lockJson = JSON.parse(fs.readFileSync(lockFile, 'utf8')) as Record<string, unknown>;
    assert.equal(lockJson.pid, process.pid);
    assert.equal(lockJson.port, port);
    assert.equal(lockJson.sessionIdHash, hash);
    assert.equal(typeof lockJson.startedAt, 'number');

    // Active lock owned by a live PID with fresh startedAt -> duplicate, not acquired.
    const duplicate = tryAcquireClaudeHookLock({ stateDir, port, sessionId: 'sess-1', timeoutSec: 10 });
    assert.equal(duplicate.acquired, false);

    assert.equal(releaseClaudeHookLock(stateDir, port, 'sess-1'), true);
    assert.equal(fs.existsSync(lockFile), false);
    assert.equal(releaseClaudeHookLock(stateDir, port, 'sess-1'), false);

    // Dead PID lock is stale and cleaned, then acquired.
    const deadPort = 45002;
    const deadLock = claudeHookLockPath(stateDir, deadPort, 'sess-dead');
    fs.writeFileSync(
      deadLock,
      JSON.stringify({
        pid: 2_147_483_647,
        port: deadPort,
        sessionIdHash: claudeHookSessionHash(deadPort, 'sess-dead'),
        startedAt: Date.now(),
      }),
      { mode: 0o600 },
    );
    const reclaimed = tryAcquireClaudeHookLock({ stateDir, port: deadPort, sessionId: 'sess-dead', timeoutSec: 10 });
    assert.equal(reclaimed.acquired, true);
    assert.equal(
      (JSON.parse(fs.readFileSync(deadLock, 'utf8')) as { pid: number }).pid,
      process.pid,
    );
    releaseClaudeHookLock(stateDir, deadPort, 'sess-dead');

    // Live PID but older than timeoutSec + 120 s is stale too.
    const stalePort = 45003;
    const staleLock = claudeHookLockPath(stateDir, stalePort, 'sess-stale-time');
    fs.writeFileSync(
      staleLock,
      JSON.stringify({
        pid: process.ppid,
        port: stalePort,
        sessionIdHash: claudeHookSessionHash(stalePort, 'sess-stale-time'),
        startedAt: Date.now() - 10_000_000,
      }),
      { mode: 0o600 },
    );
    const staleReclaimed = tryAcquireClaudeHookLock({ stateDir, port: stalePort, sessionId: 'sess-stale-time', timeoutSec: 10 });
    assert.equal(staleReclaimed.acquired, true);
    releaseClaudeHookLock(stateDir, stalePort, 'sess-stale-time');

    // Seq state: 0600, fields, loose-permission file rejected.
    const seqFile = writeClaudeHookSeq(stateDir, port, 'sess-1', 7, '2026-12-21T10:00:00.000Z');
    assert.equal(seqFile, claudeHookSeqPath(stateDir, port, 'sess-1'));
    assert.equal(fs.statSync(seqFile).mode & 0o777, 0o600);
    const raw = JSON.parse(fs.readFileSync(seqFile, 'utf8')) as Record<string, unknown>;
    assert.equal(raw.lastSeq, 7);
    assert.equal(raw.port, port);
    assert.equal(raw.hubStartedAt, '2026-12-21T10:00:00.000Z');
    assert.equal(typeof raw.updatedAt, 'string');
    assert.deepEqual(readClaudeHookSeq(stateDir, port, 'sess-1')?.lastSeq, 7);
    fs.chmodSync(seqFile, 0o644);
    assert.equal(readClaudeHookSeq(stateDir, port, 'sess-1'), null);
  } finally {
    fs.rmSync(stateDir, { recursive: true, force: true });
  }
});

test('Claude stop hook exits 0 silently and quickly when the Hub is down or rejects the token (401)', async (t: TestContext) => {
  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-claude-hook-down-'));
  t.after(() => fs.rmSync(stateDir, { recursive: true, force: true }));

  // No Hub descriptor at all -> immediate silent exit 0.
  const started = Date.now();
  const downHook = spawnStopHook(45010, stateDir, { session_id: 'sess-down' }, ['--timeout', '20']);
  const downResult = await downHook.done;
  assert.equal(downResult.code, 0);
  assert.equal(downResult.stdout, '');
  assert.equal(downResult.stderr, '');
  assert.ok(Date.now() - started < 5_000, 'Hub-down exit must be fast');

  // Healthy Hub but a wrong token in the descriptor -> GET /wait returns 401 -> silent exit 0.
  const hub = await startTestHub(t, 'trop-claude-hook-401-');
  const wrongToken = 'e'.repeat(64);
  writeHubDescriptor(
    {
      port: hub.port,
      host: '127.0.0.1',
      pid: process.pid,
      workspace: fs.realpathSync(hub.workspaceDir),
      token: wrongToken,
      author: 'r.pr. Jan Testowy',
      startedAt: new Date().toISOString(),
    },
    hub.stateDir,
  );
  const unauthorizedHook = spawnStopHook(hub.port, hub.stateDir, { session_id: 'sess-401' }, ['--timeout', '20']);
  const unauthorizedResult = await unauthorizedHook.done;
  assert.equal(unauthorizedResult.code, 0);
  assert.equal(unauthorizedResult.stdout, '');
  assert.equal(unauthorizedResult.stderr, '');
  assert.equal(fs.existsSync(claudeHookLockPath(hub.stateDir, hub.port, 'sess-401')), false);
});

test('Claude stop hook round-trip: stop_hook_active re-arms, privacy-safe pointer exits 2, gap replay, timeout and SIGTERM exit 0', async (t: TestContext) => {
  const hub = await startTestHub(t, 'trop-claude-hook-roundtrip-');
  const canary = 'CANARY_PRIVATE_TASK_TEXT_NEVER_IN_HOOK_STDERR_42';
  const { docId, taskId, quote } = await openAndCreateTask(hub, canary);
  const sessionId = 'sess-roundtrip';

  // Turn 2 after a wakeup sets stop_hook_active: true — the hook MUST still arm for the next click.
  const hookA = spawnStopHook(
    hub.port,
    hub.stateDir,
    { session_id: sessionId, stop_hook_active: true },
    ['--timeout', '20'],
  );
  t.after(() => {
    try {
      hookA.child.kill('SIGTERM');
    } catch {
      // Already exited.
    }
  });
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === true,
    'claudeHookConnected true after hook A connects',
  );
  const connected = await getListeners(hub);
  assert.equal(connected.claudeHookListenerCount, 1);
  assert.equal(connected.waitForTasksCount, 1);
  assert.equal(connected.listenerCount, 1);

  // DocumentSnapshot exposes the additive listener fields as well.
  const active = (await (
    await fetch(`${hub.origin}/api/documents/active?docId=${encodeURIComponent(docId)}`, {
      headers: { 'X-LexDocx-Token': hub.token },
    })
  ).json()) as { active?: { snapshot?: DocumentSnapshot } };
  assert.equal(active.active?.snapshot?.claudeHookConnected, true);
  assert.equal(active.active?.snapshot?.assistantListenerCount, 1);

  const firstDispatch = await dispatchTasks(hub, docId);
  assert.equal(firstDispatch.dispatchSeq, 1);
  assert.equal(firstDispatch.deliveredCount, 1);

  const wokeA = await hookA.done;
  assert.equal(wokeA.code, 2, `expected wakeup exit 2, stderr=${wokeA.stderr}`);
  assert.equal(wokeA.stdout, '');
  assert.match(wokeA.stderr, /wysyłka #1/);
  assert.match(wokeA.stderr, new RegExp(docId));
  assert.equal(wokeA.stderr.includes(canary), false, 'pointer must not leak private task text');
  assert.equal(wokeA.stderr.includes(taskId), false, 'pointer must not leak li_ task id');
  assert.equal(wokeA.stderr.includes('li_'), false, 'pointer must not leak li_ ids');
  assert.equal(wokeA.stderr.includes(quote), false, 'pointer must not leak contract quote');

  // lastSeq persisted 0600 right before wake; lock released.
  const seqFile = claudeHookSeqPath(hub.stateDir, hub.port, sessionId);
  assert.equal(fs.existsSync(seqFile), true);
  assert.equal(fs.statSync(seqFile).mode & 0o777, 0o600);
  const savedSeq = readClaudeHookSeq(hub.stateDir, hub.port, sessionId);
  assert.equal(savedSeq?.lastSeq, 1);
  assert.equal(savedSeq?.port, hub.port);
  assert.equal(typeof savedSeq?.hubStartedAt, 'string');
  const lockFile = claudeHookLockPath(hub.stateDir, hub.port, sessionId);
  assert.equal(fs.existsSync(lockFile), false);

  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === false,
    'claudeHookConnected false after hook A exits',
  );
  assert.equal((await getListeners(hub)).listenerCount, 0);

  // Busy gap: lawyer clicks while Claude is busy (no hook parked) -> second hook gets #2 immediately.
  const secondDispatch = await dispatchTasks(hub, docId);
  assert.equal(secondDispatch.dispatchSeq, 2);
  const hookB = spawnStopHook(
    hub.port,
    hub.stateDir,
    { session_id: sessionId, stop_hook_active: true },
    ['--timeout', '20'],
  );
  const wokeB = await hookB.done;
  assert.equal(wokeB.code, 2, `expected immediate gap wakeup, stderr=${wokeB.stderr}`);
  assert.match(wokeB.stderr, /wysyłka #2/);
  assert.equal(wokeB.stderr.includes(canary), false);
  assert.equal(readClaudeHookSeq(hub.stateDir, hub.port, sessionId)?.lastSeq, 2);
  assert.equal(fs.existsSync(lockFile), false);
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === false,
    'claudeHookConnected false after hook B exits',
  );

  // Timeout: exit 0 silently, never advance lastSeq, release lock.
  const hookC = spawnStopHook(
    hub.port,
    hub.stateDir,
    { session_id: sessionId },
    ['--timeout', '0.4'],
  );
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === true,
    'claudeHookConnected true for timeout hook',
  );
  const timeoutResult = await hookC.done;
  assert.equal(timeoutResult.code, 0);
  assert.equal(timeoutResult.stdout, '');
  assert.equal(timeoutResult.stderr, '');
  assert.equal(readClaudeHookSeq(hub.stateDir, hub.port, sessionId)?.lastSeq, 2);
  assert.equal(fs.existsSync(lockFile), false);
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === false,
    'claudeHookConnected false after timeout exit',
  );

  // SIGTERM: exit 0 silently, release lock, drop claudeHookConnected.
  const hookD = spawnStopHook(
    hub.port,
    hub.stateDir,
    { session_id: sessionId },
    ['--timeout', '20'],
  );
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === true,
    'claudeHookConnected true before SIGTERM',
  );
  assert.equal(fs.existsSync(lockFile), true);
  hookD.child.kill('SIGTERM');
  const sigtermResult = await hookD.done;
  assert.equal(sigtermResult.code, 0);
  assert.equal(sigtermResult.stdout, '');
  assert.equal(sigtermResult.stderr, '');
  assert.equal(fs.existsSync(lockFile), false);
  assert.equal(readClaudeHookSeq(hub.stateDir, hub.port, sessionId)?.lastSeq, 2);
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === false,
    'claudeHookConnected false after SIGTERM',
  );
});

test('Claude stop hook singleton: concurrent duplicate exits 0 silently; stale dead-PID lock is cleaned', async (t: TestContext) => {
  const hub = await startTestHub(t, 'trop-claude-hook-singleton-');
  const sessionId = 'sess-dup';
  const lockFile = claudeHookLockPath(hub.stateDir, hub.port, sessionId);

  const hookA = spawnStopHook(hub.port, hub.stateDir, { session_id: sessionId }, ['--timeout', '20']);
  t.after(() => {
    try {
      hookA.child.kill('SIGTERM');
    } catch {
      // Already exited.
    }
  });
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === true,
    'hook A connected',
  );
  assert.equal(fs.existsSync(lockFile), true);

  const hookB = spawnStopHook(hub.port, hub.stateDir, { session_id: sessionId }, ['--timeout', '20']);
  const duplicateResult = await hookB.done;
  assert.equal(duplicateResult.code, 0);
  assert.equal(duplicateResult.stdout, '');
  assert.equal(duplicateResult.stderr, '');
  assert.equal(hookA.child.exitCode, null, 'first hook stays parked');
  const listeners = await getListeners(hub);
  assert.equal(listeners.claudeHookConnected, true);
  assert.equal(listeners.claudeHookListenerCount, 1);
  assert.equal(listeners.listenerCount, 1);

  const stoppedA = await killAndWaitChild(hookA, 'SIGTERM');
  assert.equal(stoppedA.code, 0);
  assert.equal(stoppedA.stderr, '');
  assert.equal(fs.existsSync(lockFile), false);
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === false,
    'hook A disconnect after SIGTERM',
  );

  // Stale lock from a dead PID is cleaned and the hook arms normally.
  const staleSession = 'sess-stale-dead-pid';
  const staleLock = claudeHookLockPath(hub.stateDir, hub.port, staleSession);
  fs.writeFileSync(
    staleLock,
    JSON.stringify({
      pid: 2_147_483_647,
      port: hub.port,
      sessionIdHash: claudeHookSessionHash(hub.port, staleSession),
      startedAt: Date.now(),
    }),
    { mode: 0o600 },
  );
  const hookC = spawnStopHook(hub.port, hub.stateDir, { session_id: staleSession }, ['--timeout', '20']);
  t.after(() => {
    try {
      hookC.child.kill('SIGTERM');
    } catch {
      // Already exited.
    }
  });
  await waitFor(
    async () => (await getListeners(hub)).claudeHookConnected === true,
    'stale-lock hook C connected',
  );
  const rewritten = JSON.parse(fs.readFileSync(staleLock, 'utf8')) as { pid: number };
  assert.equal(rewritten.pid, hookC.child.pid);
  const stoppedC = await killAndWaitChild(hookC, 'SIGTERM');
  assert.equal(stoppedC.code, 0);
  assert.equal(stoppedC.stderr, '');
  assert.equal(fs.existsSync(staleLock), false);
});

test('Claude stop hook does not stall after a Hub restart when saved lastSeq is higher than the new Hub dispatchSeq', async (t: TestContext) => {
  const hub = await startTestHub(t, 'trop-claude-hook-restart-');
  const sessionId = 'sess-restart';
  const { docId } = await openAndCreateTask(hub, 'Zadanie po restarcie Huba.');
  const dispatched = await dispatchTasks(hub, docId);
  assert.equal(dispatched.dispatchSeq, 1);

  // Simulate a saved seq from the previous Hub lifetime (higher than the new Hub's dispatchSeq=1)
  // while the descriptor's hubStartedAt matches: the Hub must reset the baseline instead of stalling.
  writeClaudeHookSeq(hub.stateDir, hub.port, sessionId, 5, new Date().toISOString());

  const hook = spawnStopHook(
    hub.port,
    hub.stateDir,
    { session_id: sessionId },
    ['--timeout', '20'],
  );
  t.after(() => {
    try {
      hook.child.kill('SIGTERM');
    } catch {
      // Already exited.
    }
  });
  const started = Date.now();
  const result = await hook.done;
  assert.equal(result.code, 2, `expected replay despite stale lastSeq, stderr=${result.stderr}`);
  assert.ok(Date.now() - started < 8_000, 'stale lastSeq must not wait for a timeout');
  assert.match(result.stderr, /wysyłka #1/);
  assert.equal(readClaudeHookSeq(hub.stateDir, hub.port, sessionId)?.lastSeq, 1);
  assert.equal(fs.existsSync(claudeHookLockPath(hub.stateDir, hub.port, sessionId)), false);
});

test('Hub tracks claude-code waiters in listener status and tasks:listeners events', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-claude-hook-hub-unit-'));
  const hub = new LexDocxHubService(dir, '', { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const events: Array<Record<string, unknown>> = [];
  hub.subscribe((event) => {
    if (event.type === 'tasks:listeners') events.push(event.payload as Record<string, unknown>);
  });

  const ac = new AbortController();
  const waiting = hub.waitForTaskDispatch({ client: 'claude-code', timeoutMs: 5_000, signal: ac.signal });
  const statusOn = hub.getTaskListenerStatus();
  assert.equal(statusOn.claudeHookConnected, true);
  assert.equal(statusOn.claudeHookListenerCount, 1);
  assert.equal(statusOn.waitForTasksCount, 1);
  assert.equal(statusOn.listenerCount, 1);
  assert.equal(events.at(-1)?.claudeHookConnected, true);
  assert.equal(events.at(-1)?.count, 1);

  ac.abort();
  await waiting;
  const statusOff = hub.getTaskListenerStatus();
  assert.equal(statusOff.claudeHookConnected, false);
  assert.equal(statusOff.claudeHookListenerCount, 0);
  assert.equal(statusOff.listenerCount, 0);
  assert.equal(events.at(-1)?.claudeHookConnected, false);
  assert.equal(events.at(-1)?.count, 0);
});
