/**
 * Finding (or starting) the local hub for the MCP stdio server, independent of the working directory
 * (BEZ-07). The hub publishes `hub-<port>.json` in a per-user 0700 state directory (see hub/discovery.ts).
 */
import { inProcessHubLauncher } from './hub-launcher';
import { spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { TaskDispatchEvent } from '../core/types';
import { ensureStateDir, hubStateDir, listHubDescriptors, type HubDescriptor } from '../hub/discovery';
import { findPackageRoot, freshPrebuilt } from '../hub/prebuilt.mjs';

export interface McpOptions {
  workspace?: string;
  port?: number;
  author?: string;
  noOpen: boolean;
  printUrl: boolean;
  waitForTasks: boolean;
  bindT3?: boolean;
  unbindT3?: boolean;
  claudeStopHook?: boolean;
  timeoutSec?: number;
  t3ThreadId?: string;
  t3CliPath?: string;
  docId?: string;
  afterSeq?: number;
  unknown: string[];
}

const VALUE_FLAGS = new Set(['--workspace', '--port', '--author', '--doc', '--after-seq', '--t3-thread', '--t3-cli', '--timeout']);

/** Parses `--workspace`, `--port`, `--author`, `--no-open`, `--print-url`, `--wait-for-tasks`, `--bind-t3`, `--unbind-t3`, `--claude-stop-hook`, `--timeout`, `--t3-thread`, `--t3-cli`, `--doc`, `--after-seq`. */
export function parseMcpArgs(argv: string[], cwd = process.cwd()): McpOptions {
  const options: McpOptions = { noOpen: false, printUrl: false, waitForTasks: false, unknown: [] };
  for (let i = 0; i < argv.length; i++) {
    let flag = argv[i];
    let value: string | undefined;
    const eq = flag.indexOf('=');
    if (flag.startsWith('--') && eq > 0) {
      value = flag.slice(eq + 1);
      flag = flag.slice(0, eq);
    }
    if (flag === '--no-open') options.noOpen = true;
    else if (flag === '--print-url') options.printUrl = true;
    else if (flag === '--wait-for-tasks') options.waitForTasks = true;
    else if (flag === '--bind-t3') options.bindT3 = true;
    else if (flag === '--unbind-t3') options.unbindT3 = true;
    else if (flag === '--claude-stop-hook') options.claudeStopHook = true;
    else if (VALUE_FLAGS.has(flag)) {
      if (value === undefined) {
        value = argv[i + 1];
        if (value === undefined || value.startsWith('--')) throw new Error(`Brak wartości dla ${flag}.`);
        i++;
      }
      if (flag === '--workspace') {
        if (!value.trim()) throw new Error('Brak wartości dla --workspace.');
        options.workspace = path.resolve(cwd, value.replace(/^~(?=$|[\\/])/, os.homedir()));
      } else if (flag === '--port') {
        const port = Number(value);
        if (!/^\d+$/.test(value) || port > 65535) {
          throw new Error(`Nieprawidłowy numer portu „${value}” (oczekiwano liczby 0–65535).`);
        }
        if (port > 0) options.port = port;
      } else if (flag === '--doc') {
        if (!value.trim()) throw new Error('Brak wartości dla --doc.');
        options.docId = value.trim();
      } else if (flag === '--t3-thread') {
        if (!value.trim()) throw new Error('Brak wartości dla --t3-thread.');
        options.t3ThreadId = value.trim();
      } else if (flag === '--t3-cli') {
        if (!value.trim()) throw new Error('Brak wartości dla --t3-cli.');
        options.t3CliPath = path.resolve(cwd, value.replace(/^~(?=$|[\\/])/, os.homedir()));
      } else if (flag === '--after-seq') {
        const seq = Number(value);
        if (!/^\d+$/.test(value) || !Number.isSafeInteger(seq)) {
          throw new Error(`Nieprawidłowy numer sekwencji --after-seq „${value}” (oczekiwano liczby całkowitej >= 0).`);
        }
        options.afterSeq = seq;
      } else if (flag === '--timeout') {
        const sec = Number(value);
        if (!Number.isFinite(sec) || sec <= 0) {
          throw new Error(`Nieprawidłowa wartość --timeout „${value}” (oczekiwano liczby sekund > 0).`);
        }
        options.timeoutSec = sec;
      } else {
        options.author = value;
      }
    } else {
      options.unknown.push(argv[i]);
    }
  }
  return options;
}

function realpathOrResolve(target: string): string {
  try {
    return fs.realpathSync(target);
  } catch {
    return path.resolve(target);
  }
}

export type HubChoice =
  | { kind: 'found'; hub: HubDescriptor }
  | { kind: 'mismatch'; hub: HubDescriptor; requested: string }
  | { kind: 'none' };

/** Picks a running hub for the requested port/workspace (pure: the caller supplies the descriptors). */
export function chooseHub(descriptors: HubDescriptor[], options: Pick<McpOptions, 'port' | 'workspace'>): HubChoice {
  const byPort = options.port ? descriptors.filter((d) => d.port === options.port) : descriptors;
  if (byPort.length === 0) return { kind: 'none' };
  if (!options.workspace) return { kind: 'found', hub: byPort[0] };
  const requested = realpathOrResolve(options.workspace);
  const match = byPort.find((d) => d.workspace === requested);
  if (match) return { kind: 'found', hub: match };
  if (options.port) return { kind: 'mismatch', hub: byPort[0], requested };
  return { kind: 'none' };
}

export function hubBaseUrl(hub: Pick<HubDescriptor, 'port' | 'host'>): string {
  const host = hub.host === '::1' ? '[::1]' : hub.host || '127.0.0.1';
  return `http://${host}:${hub.port}`;
}

async function isHealthy(hub: HubDescriptor): Promise<boolean> {
  try {
    const response = await fetch(`${hubBaseUrl(hub)}/api/health`, { signal: AbortSignal.timeout(1500) });
    const body = (await response.json()) as { service?: string };
    return response.ok && body.service === 'lex-docx-mcp-hub';
  } catch {
    return false;
  }
}

async function findRunningHub(options: Pick<McpOptions, 'port' | 'workspace'>): Promise<HubChoice> {
  const alive: HubDescriptor[] = [];
  for (const descriptor of listHubDescriptors()) {
    if (await isHealthy(descriptor)) alive.push(descriptor);
  }
  return chooseHub(alive, options);
}

/**
 * Node arguments that start the hub: the prebuilt `dist/hub.mjs` when it is built and up to date (no tsx,
 * faster cold start), otherwise `server.ts` through tsx (dev checkout, missing or stale build).
 */
export function hubEntryArgs(packageRoot = findPackageRoot(import.meta.url), env: NodeJS.ProcessEnv = process.env): { args: string[]; prebuilt: boolean } {
  const bundle = freshPrebuilt(packageRoot, 'hub.mjs', env);
  if (bundle) return { args: [bundle], prebuilt: true };
  return { args: ['--import', import.meta.resolve('tsx'), path.join(packageRoot, 'server.ts')], prebuilt: false };
}

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** Removes launch URLs and anything that looks like a token (32+ hex digits) before text reaches the agent. */
export function redactSecrets(text: string): string {
  return text
    .replace(/#token=[A-Za-z0-9_-]+/g, '#token=[ukryto]')
    .replace(/\b[a-f0-9]{32,}\b/gi, '[ukryto]');
}

function logTail(file: string): string {
  try {
    return redactSecrets(fs.readFileSync(file, 'utf8').trim().split('\n').slice(-6).join('\n'));
  } catch {
    return '(brak dziennika)';
  }
}

async function startHub(options: McpOptions, timeoutMs = Number(process.env.LEX_HUB_START_TIMEOUT_MS) || 30_000): Promise<HubDescriptor> {
  // Resolved once, against THIS process's cwd, and handed to the hub as an absolute path.
  const stateDir = hubStateDir();
  ensureStateDir(stateDir);
  const lockFile = path.join(stateDir, 'start.lock');
  const logFile = path.join(stateDir, 'hub-start.log');
  const deadline = Date.now() + timeoutMs;

  // Only one MCP thread starts the hub; the others wait for its discovery file.
  let locked = false;
  while (!locked) {
    const existing = await findRunningHub(options);
    if (existing.kind === 'found') return existing.hub;
    if (existing.kind === 'mismatch') throw mismatchError(existing);
    try {
      fs.writeFileSync(lockFile, String(process.pid), { flag: 'wx', mode: 0o600 });
      locked = true;
    } catch {
      try {
        if (Date.now() - fs.statSync(lockFile).mtimeMs > timeoutMs) fs.unlinkSync(lockFile);
      } catch {
        // The lock vanished between the two calls: retry.
      }
      if (Date.now() > deadline) throw new Error(`Inny wątek MCP uruchamia hub od ponad ${Math.round(timeoutMs / 1000)} s; spróbuj ponownie.`);
      await sleep(200);
    }
  }

  try {
    const recheck = await findRunningHub(options);
    if (recheck.kind === 'found') return recheck.hub;
    if (recheck.kind === 'mismatch') throw mismatchError(recheck);

    const launchInProcess = inProcessHubLauncher();
    if (launchInProcess) {
      await launchInProcess({ workspace: options.workspace!, port: options.port ?? 0, author: options.author });
      const started = await findRunningHub(options);
      if (started.kind === 'found') return started.hub;
      throw new Error('Edytor TropWord uruchomił się, ale nie zgłosił swojego adresu. Uruchom ponownie aplikację AI.');
    }

    const packageRoot = findPackageRoot(import.meta.url);
    const args = [
      ...hubEntryArgs(packageRoot).args,
      '--workspace', options.workspace!, '--port', String(options.port ?? 0),
    ];
    if (options.author) args.push('--author', options.author);
    if (options.noOpen || options.printUrl) args.push('--no-open');
    // The hub's stdout goes to hub-start.log: it must not print the one-time URL there.
    args.push('--no-print-token');
    const hubEnv: NodeJS.ProcessEnv = { ...process.env, LEX_HUB_STATE_DIR: stateDir };
    if (process.env.LEX_UI_DIR?.trim()) hubEnv.LEX_UI_DIR = path.resolve(process.env.LEX_UI_DIR.trim());
    const logFd = fs.openSync(logFile, 'w', 0o600);
    const child = spawn(process.execPath, args, {
      cwd: packageRoot, detached: true, stdio: ['ignore', logFd, logFd], env: hubEnv,
    });
    fs.closeSync(logFd);
    let exitCode: number | null | undefined;
    child.once('exit', (code) => { exitCode = code; });
    child.once('error', (error) => { exitCode = -1; fs.appendFileSync(logFile, `${error.message}\n`); });
    child.unref();

    while (Date.now() < deadline) {
      const started = (await findRunningHub(options));
      if (started.kind === 'found') return started.hub;
      if (exitCode !== undefined) {
        throw new Error(
          `Hub nie wystartował (proces zakończył się kodem ${exitCode}). Ostatnie linie dziennika ${logFile}:\n${logTail(logFile)}`
        );
      }
      await sleep(150);
    }
    throw new Error(`Hub nie zgłosił się w ${Math.round(timeoutMs / 1000)} s. Ostatnie linie dziennika ${logFile}:\n${logTail(logFile)}`);
  } finally {
    try {
      fs.unlinkSync(lockFile);
    } catch {
      // Already removed.
    }
  }
}

function mismatchError(choice: Extract<HubChoice, { kind: 'mismatch' }>): Error {
  return new Error(
    `Hub na porcie ${choice.hub.port} pracuje na katalogu „${choice.hub.workspace}”, a podano --workspace „${choice.requested}”. ` +
    'Użyj tego samego katalogu albo innego portu.'
  );
}

/** Returns a healthy hub matching the options, starting one when `--workspace` is given and none runs. */
export async function resolveHub(options: McpOptions): Promise<HubDescriptor> {
  const found = await findRunningHub(options);
  if (found.kind === 'found') {
    if (options.author && found.hub.author && options.author !== found.hub.author) {
      console.error(
        `[lex-docx-mcp] Hub na porcie ${found.hub.port} już działa z autorem „${found.hub.author}”; --author „${options.author}” nie zmienia działającego huba.`
      );
    }
    return found.hub;
  }
  if (found.kind === 'mismatch') throw mismatchError(found);
  if (!options.workspace) {
    throw new Error(
      `Nie znaleziono działającego huba TropWord (sprawdzono pliki hub-<port>.json w ${hubStateDir()}` +
      `${options.port ? ` dla portu ${options.port}` : ''}). ` +
      'Podaj --workspace <katalog spraw>, aby hub uruchomił się automatycznie, albo uruchom go ręcznie (npm run dev).'
    );
  }
  return startHub(options);
}

/** Asks the hub for a fresh one-time browser URL (POST /api/auth/launch). */
export async function requestLaunchUrl(hub: HubDescriptor): Promise<string> {
  const response = await fetch(`${hubBaseUrl(hub)}/api/auth/launch`, {
    method: 'POST',
    headers: { 'X-LexDocx-Token': hub.token },
  });
  const body = (await response.json()) as { url?: string; error?: string };
  if (!response.ok || !body.url) {
    throw new Error(body.error || `Hub nie wydał adresu (HTTP ${response.status}).`);
  }
  return body.url;
}

/**
 * Long-polls `GET /api/instructions/wait` in 25 s chunks with a stable `watcherId` until the lawyer clicks
 * "Wyślij do Asystenta" (or auto-sends a task), then returns the `TaskDispatchEvent` (or `null` when aborted).
 */
export async function waitForDispatchedTasks(
  hub: HubDescriptor,
  options: { docId?: string; afterSeq?: number; signal?: AbortSignal; chunkTimeoutMs?: number } = {},
): Promise<TaskDispatchEvent | null> {
  const watcherId = crypto.randomBytes(6).toString('hex');
  const chunkTimeoutMs = options.chunkTimeoutMs ?? 25_000;
  let afterSeq = options.afterSeq;

  while (!options.signal?.aborted) {
    const params = new URLSearchParams({
      watcherId,
      timeoutMs: String(chunkTimeoutMs),
    });
    if (options.docId) params.set('docId', options.docId);
    if (typeof afterSeq === 'number') params.set('afterSeq', String(afterSeq));

    let response: Response;
    try {
      response = await fetch(`${hubBaseUrl(hub)}/api/instructions/wait?${params.toString()}`, {
        headers: { 'X-LexDocx-Token': hub.token },
        signal: options.signal,
      });
    } catch (err) {
      if (options.signal?.aborted) return null;
      throw new Error(
        `Utracono połączenie z Hubem TropWord na porcie ${hub.port}: ${err instanceof Error ? err.message : String(err)}`,
      );
    }

    const body = (await response.json().catch(() => ({}))) as {
      ok?: boolean;
      event?: TaskDispatchEvent;
      timeout?: boolean;
      lastDispatchSeq?: number;
      error?: string;
    };
    if (!response.ok) {
      throw new Error(body.error || `Hub odrzucił nasłuch zadań (HTTP ${response.status}).`);
    }
    if (body.event) return body.event;
    if (typeof body.lastDispatchSeq === 'number' && afterSeq === undefined) {
      afterSeq = body.lastDispatchSeq;
    }
  }
  return null;
}

/** Binds a local T3 Code thread on the running Hub so "Wyślij do Asystenta" wakes an idle thread via `t3 thread send`. */
export async function bindT3ThreadOnHub(
  hub: HubDescriptor,
  input: { threadId: string; cliPath?: string; baseDir?: string },
): Promise<{ threadId: string; boundAt: string; listenerCount: number }> {
  const response = await fetch(`${hubBaseUrl(hub)}/api/instructions/t3-target`, {
    method: 'POST',
    headers: {
      'X-LexDocx-Token': hub.token,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      threadId: input.threadId,
      ...(input.cliPath ? { cliPath: input.cliPath } : {}),
      ...(input.baseDir ? { baseDir: input.baseDir } : {}),
    }),
  });
  const body = (await response.json().catch(() => ({}))) as {
    ok?: boolean;
    target?: { threadId: string; boundAt: string };
    listenerCount?: number;
    error?: string;
  };
  if (!response.ok || !body.target) {
    throw new Error(body.error || `Hub odrzucił podpięcie wątku T3 Code (HTTP ${response.status}).`);
  }
  return {
    threadId: body.target.threadId,
    boundAt: body.target.boundAt,
    listenerCount: typeof body.listenerCount === 'number' ? body.listenerCount : 1,
  };
}

/** Unbinds any T3 Code thread target currently stored on the running Hub. */
export async function unbindT3ThreadOnHub(hub: HubDescriptor): Promise<{ removed: boolean; listenerCount: number }> {
  const response = await fetch(`${hubBaseUrl(hub)}/api/instructions/t3-target`, {
    method: 'DELETE',
    headers: { 'X-LexDocx-Token': hub.token },
  });
  const body = (await response.json().catch(() => ({}))) as {
    ok?: boolean;
    removed?: boolean;
    listenerCount?: number;
    error?: string;
  };
  if (!response.ok) {
    throw new Error(body.error || `Hub odrzucił odpięcie wątku T3 Code (HTTP ${response.status}).`);
  }
  return {
    removed: body.removed === true,
    listenerCount: typeof body.listenerCount === 'number' ? body.listenerCount : 0,
  };
}
