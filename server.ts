import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import express, { type ErrorRequestHandler } from 'express';
import { readSavedAuthor, removeHubDescriptor, writeHubDescriptor, writeSavedAuthor, hubStateDir } from './src/hub/discovery';
import { openInBrowser } from './src/hub/open-browser';
import { findPackageRoot, isServerBundleFile } from './src/hub/prebuilt.mjs';
import { LexDocxHubService } from './src/hub/hub-service';
import { EDITOR_FLUSH_TIMEOUT_MS } from './src/hub/editor-sync';
import type { DocumentSnapshot } from './src/core/types';
import { parseCliArgs } from './src/server/cli-args';
import {
  assertUiDirectoriesSafe, createHostOriginGuards, installApiGuards, installAuthLoopbackGuard, isIpv4Loopback,
  slimModelForFolio,
} from './src/server/http-guards';
import { BROWSER_SESSION_TTL_MS, createBrowserSessions } from './src/server/browser-sessions';
import { attachLiveSync } from './src/server/live-sync';
import type { ServerRouteContext } from './src/server/routes/route-context';
import { logRefusedExchange, registerAuthRoutes } from './src/server/routes/auth';
import { registerWorkspaceRoutes } from './src/server/routes/workspace';
import { registerDocumentRoutes } from './src/server/routes/documents';
import { registerEditorRoutes } from './src/server/routes/editor';
import { registerExportRoutes } from './src/server/routes/export';
import { registerCompareRoutes } from './src/server/routes/compare';
import { registerMcpRoutes } from './src/server/routes/mcp';

// Public surface of the server module (tests and launchers import these from here).
export { BROWSER_SESSION_TTL_MS, slimModelForFolio };
export { slimResponseBody, slimSnapshotForFolio } from './src/server/http-guards';

/**
 * Directory of this package (not the process cwd): the built UI lives in `<packageRoot>/dist`. Found by walking up
 * to package.json, so it is the same when this file runs from source (`server.ts`) or as the bundle `dist/hub.mjs`.
 */
const packageRoot = findPackageRoot(import.meta.url);

interface ServerOptions {
  port?: number;
  host?: string;
  workspace?: string;
  author?: string;
  token?: string;
  /** Serve the UI at all (tests start API-only hubs with `false`). */
  serveUi?: boolean;
  /** Explicit development mode: Vite middleware from the package directory instead of the built UI. */
  dev?: boolean;
  /** Directory with the built UI (default `<package>/dist`, or `LEX_UI_DIR`). Never the workspace. */
  uiDir?: string;
  /** Lifetime of a one-time launch token (the `#token=` fragment of the URL printed by the hub). */
  launchTokenTtlMs?: number;
  /** Demo/tests only: write synthetic sample contracts into an empty workspace. Off by default (A17). */
  demo?: boolean;
  /** Hub state directory (token files); only used to refuse a UI directory that overlaps it. */
  stateDir?: string;
  /** R3: how long an agent's operation waits for the editing window's save (decision 7: up to about 3 s). */
  editorFlushTimeoutMs?: number;
  /**
   * R3n D1: keep window sessions across a hub restart (the CLI hub does; tests opt in): SHA-256 hashes of the session
   * ids with their expiry, in `browser-sessions-<port>.json` of the state directory (mode 0600).
   */
  persistBrowserSessions?: boolean;
  /** R3n D1: lifetime of a window session (default 12 h). */
  browserSessionTtlMs?: number;
}

export async function createServer({
  port = 3000,
  host = '127.0.0.1',
  workspace = path.resolve(process.cwd(), 'workspace-samples'),
  author = '',
  token: sessionToken = crypto.randomBytes(32).toString('hex'),
  serveUi = true,
  dev = false,
  uiDir = process.env.LEX_UI_DIR?.trim() || path.join(packageRoot, 'dist'),
  launchTokenTtlMs = 10 * 60 * 1000,
  demo = false,
  stateDir = hubStateDir(),
  editorFlushTimeoutMs = EDITOR_FLUSH_TIMEOUT_MS,
  persistBrowserSessions = false,
  browserSessionTtlMs = BROWSER_SESSION_TTL_MS,
}: ServerOptions = {}) {
  const listenAddress = host === 'localhost' ? '127.0.0.1' : host;
  if (listenAddress !== '::1' && !isIpv4Loopback(listenAddress)) {
    throw new Error('Hub może nasłuchiwać wyłącznie na adresie lokalnym (loopback).');
  }
  const WORKSPACE_DIR = workspace;
  let PORT = port;
  const guards = createHostOriginGuards(listenAddress, () => PORT);
  const { isAllowedHost, isAllowedOrigin } = guards;

  assertUiDirectoriesSafe({ serveUi, dev, packageRoot, workspaceDir: WORKSPACE_DIR, uiDir, stateDir });

  // D16: the legacy ooxml engine and sheet window are removed; an old setting is ignored, but said once.
  for (const flag of ['LEXDOCX_ENGINE', 'LEXDOCX_UI'] as const) {
    if (process.env[flag]) console.warn(`[TropWord Hub] Ustawienie ${flag}=${process.env[flag]} jest ignorowane: starszy silnik i starsze okno zostały usunięte, hub działa zawsze na silniku folio.`);
  }
  const hub = new LexDocxHubService(WORKSPACE_DIR, author, {
    onRememberAuthor: (remembered) => {
      writeSavedAuthor(remembered, stateDir);
    },
    ...(persistBrowserSessions && port > 0 ? { t3TargetFile: path.join(stateDir, `t3-target-${port}.json`) } : {}),
  });
  const DEFAULT_AUTHOR = hub.isAuthorConfigured() ? hub.defaultAuthor : '';
  /**
   * PR4: stamps an HTTP answer carrying `{ model, snapshot, audit }` with the `stateSeq`/`hubEpoch` of the `doc:state`
   * the hub emitted for that same snapshot, so the window drops the WebSocket copy of it (or this copy) as a duplicate.
   * An answer without a snapshot, or with one the hub never emitted, is returned with `hubEpoch` only (always applied).
   */
  const withStateStamp = <T extends object>(out: T): T & { stateSeq?: number; hubEpoch?: string } => {
    const snapshot = (out as { snapshot?: unknown }).snapshot;
    if (!snapshot || typeof snapshot !== 'object') return out;
    return { ...out, ...hub.stateStampOf(snapshot as DocumentSnapshot) };
  };
  if (demo) await hub.ensureSampleContracts();

  // Open the primary Polish IT contract on startup so workspace is immediately live
  const initialFiles = hub.listWorkspaceFiles();
  if (initialFiles.length > 0) {
    const preferred =
      initialFiles.find((f) => f.fileName === 'Umowa_wspolpracy_IT_2026.docx') ??
      initialFiles[0];
    try {
      await hub.openDocument(preferred.relativePath, 'review');
    } catch (error) {
      console.error(error instanceof Error ? error.message : error);
    }
  }

  const app = express();
  logRefusedExchange(app);
  installApiGuards(app, guards);
  app.use('/api', express.json({ limit: '12mb' }));

  const sessions = createBrowserSessions({
    stateDir, getPort: () => PORT, realWorkspaceDir: hub.realWorkspaceDir, persistBrowserSessions, browserSessionTtlMs, launchTokenTtlMs, sessionToken,
  });
  const { issueLaunchToken, requireAuth } = sessions;
  const launchUrl = () =>
    `http://${listenAddress === '::1' ? '[::1]' : listenAddress}:${PORT}/#token=${issueLaunchToken()}`;

  installAuthLoopbackGuard(app);

  const mcpBinPath = path.join(packageRoot, 'bin', 'lex-docx-mcp.mjs');
  let liveSync: ReturnType<typeof attachLiveSync> | undefined;
  const routeContext: ServerRouteContext = {
    connectedWindows: () => liveSync?.connectedCount() ?? 0,
    app, hub, requireAuth, withStateStamp, defaultAuthor: DEFAULT_AUTHOR, sessionToken, getPort: () => PORT, mcpBinPath, launchUrl, sessions, isAllowedOrigin,
  };
  registerAuthRoutes(routeContext);
  registerWorkspaceRoutes(routeContext);
  registerDocumentRoutes(routeContext);
  registerEditorRoutes(routeContext);
  registerExportRoutes(routeContext);
  registerCompareRoutes(routeContext);
  registerMcpRoutes(routeContext);

  // The UI is the built `dist` of this package. Vite runs only in the explicit --dev mode. Neither mode
  // ever serves the workspace, session files or the token (BEZ-02).
  const server = http.createServer(app);
  const viteWsPath = '/__vite_hmr';
  const uiRoot = path.resolve(uiDir);
  const uiBuilt = fs.existsSync(path.join(uiRoot, 'index.html'));
  if (serveUi && !dev && !uiBuilt) {
    // The API (and thus MCP, headless) keeps working; only the browser page is missing.
    console.warn(`[TropWord Hub] Nie znaleziono zbudowanego interfejsu (${path.join(uiRoot, 'index.html')}). Zbuduj go poleceniem „npm run build”.`);
  }
  const vite = serveUi && dev
    ? await (await import('vite')).createServer({
      root: packageRoot,
      configFile: path.join(packageRoot, 'vite.config.ts'),
      appType: 'spa',
      server: {
        middlewareMode: true,
        ws: { server, path: viteWsPath },
        fs: {
          deny: [
            '.env', '.env.*', '*.{crt,pem}', '**/.git/**',
            '**/*.docx', '**/*.session.json', '**/.lex-docx-hub.token', '**/hub-*.json',
            `${hub.realWorkspaceDir}/**`, `${hub.workspaceDir}/**`,
          ],
        },
      },
    })
    : undefined;
  if (serveUi && !dev && uiBuilt) {
    // express.static follows symlinks: refuse any request whose real path leaves the UI directory.
    const realUiRoot = fs.realpathSync(uiRoot);
    app.use((req, res, next) => {
      if (req.method !== 'GET' && req.method !== 'HEAD') {
        next();
        return;
      }
      let relative: string;
      try {
        relative = decodeURIComponent(req.path);
      } catch {
        res.status(400).type('text/plain; charset=utf-8').send('Nieprawidłowy adres.');
        return;
      }
      // dist/ also holds the prebuilt server bundles (scripts/build-server.mjs); the browser never gets them.
      if (isServerBundleFile(path.posix.normalize(`/${relative.replace(/\\/g, '/')}`).slice(1))) {
        res.status(404).type('text/plain; charset=utf-8').send('Nie znaleziono.');
        return;
      }
      try {
        const real = fs.realpathSync(path.join(realUiRoot, relative));
        if (real !== realUiRoot && !real.startsWith(realUiRoot + path.sep)) {
          res.status(404).type('text/plain; charset=utf-8').send('Nie znaleziono.');
          return;
        }
      } catch {
        // Missing path: static answers 404 itself.
      }
      next();
    });
    app.use(express.static(uiRoot, {
      dotfiles: 'ignore',
      index: 'index.html',
      setHeaders: (res, filePath) => {
        // Vite content-hashes everything under /assets; the HTML shell must always be revalidated.
        const relative = path.relative(uiRoot, filePath).split(path.sep).join('/');
        if (relative.startsWith('assets/')) res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
        else if (/\.html?$/i.test(filePath)) res.setHeader('Cache-Control', 'no-cache');
      },
    }));
    // No catch-all: the UI is one page served at "/"; any other path is a plain 404, never index.html.
  } else if (serveUi && !dev) {
    app.get(/^(?!\/(?:api|ws)(?:\/|$)).*/, (_req, res) => {
      res.status(503).type('text/plain; charset=utf-8').send(
        `Interfejs przeglądarkowy nie jest zbudowany: nie znaleziono pliku ${path.join(uiRoot, 'index.html')}. Uruchom „npm run build”. Narzędzia MCP działają bez interfejsu.`
      );
    });
  } else if (vite) {
    app.use(vite.middlewares);
  }

  // Return localized JSON errors (never raw Express HTML stack traces) for body-parser / API errors.
  const apiErrorHandler: ErrorRequestHandler = (err, req, res, _next) => {
    if (res.headersSent) return;
    const errObj = err as { type?: string; status?: number; statusCode?: number };
    const status = typeof errObj?.status === 'number'
      ? errObj.status
      : typeof errObj?.statusCode === 'number'
        ? errObj.statusCode
        : 500;
    const isApi = req.path.startsWith('/api/') || req.path === '/api';
    if (errObj?.type === 'entity.too.large' || status === 413) {
      const msg = req.path === '/api/workspace/upload'
        ? 'Plik przekracza maksymalny rozmiar 25 MB i nie został zapisany.'
        : 'Żądanie przekracza dopuszczalny rozmiar.';
      res.status(413).json({ error: msg });
      return;
    }
    if (errObj?.type === 'entity.parse.failed' || (err instanceof SyntaxError && 'body' in err)) {
      res.status(400).json({ error: 'Nieprawidłowy format żądania JSON.' });
      return;
    }
    const safeStatus = status >= 400 && status < 600 ? status : 500;
    if (isApi) {
      res.status(safeStatus).json({ error: 'Wewnętrzny błąd lokalnego Huba TropWord.' });
      return;
    }
    res.status(safeStatus).type('text/plain; charset=utf-8').send('Błąd żądania.');
  };
  app.use(apiErrorHandler);

  // WebSocket live sync: /ws upgrade auth, subscriptions, broadcast, R3 flush gate, R3o S5 session expiry.
  liveSync = attachLiveSync({
    server, hub, sessions, isAllowedHost, isAllowedOrigin, editorFlushTimeoutMs,
    viteWsPath: vite ? viteWsPath : undefined,
  });

  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, listenAddress, () => {
      server.off('error', reject);
      const address = server.address();
      if (address && typeof address !== 'string') PORT = address.port;
      resolve();
    });
  });
  return {
    server,
    workspaceDir: hub.realWorkspaceDir,
    author: DEFAULT_AUTHOR,
    issueLaunchToken,
    launchUrl,
    close: async () => {
      liveSync?.detachFlushGate();
      await hub.close();
      liveSync?.terminateClients();
      await vite?.close();
      await new Promise<void>((resolve, reject) => server.close((error) => error ? reject(error) : resolve()));
      liveSync?.close();
    },
  };
}

/** Starts the Hub with command-line arguments: its own process (`runHubCli`) or inside the desktop bundle. */
export async function startServer(argv = process.argv.slice(2)) {
  const cli = parseCliArgs(argv);
  const port = cli.port ?? (Number(process.env.PORT) || 3000);
  const host = cli.host || process.env.HOST || '127.0.0.1';
  const workspace = cli.workspace || process.env.LEX_WORKSPACE || path.resolve('workspace-samples');
  const token = process.env.LEX_HUB_TOKEN || crypto.randomBytes(32).toString('hex');
  const dev = cli.dev === true || process.env.LEX_DEV === '1';
  const stateDir = hubStateDir();
  const explicitAuthor = cli.author || process.env.LEX_AUTHOR || '';
  const resolvedAuthor = explicitAuthor.trim() || readSavedAuthor(stateDir) || '';
  const { server, close, workspaceDir, author, launchUrl } = await createServer({
    port, host, workspace, author: resolvedAuthor, token, dev, stateDir,
    demo: cli.demo === true || process.env.LEX_DEMO === '1',
    persistBrowserSessions: true,
  });
  const address = server.address();
  const boundPort = address && typeof address !== 'string' ? address.port : port;
  let descriptorWritten = false;
  try {
    writeHubDescriptor({
      port: boundPort, token, pid: process.pid, workspace: workspaceDir, author,
      host: host === 'localhost' ? '127.0.0.1' : host, startedAt: new Date().toISOString(),
    }, stateDir);
    descriptorWritten = true;
  } catch (error) {
    console.error(`[TropWord Hub] Nie zapisano pliku odnajdywania huba w ${stateDir}: ${error instanceof Error ? error.message : error}`);
  }
  const removeDescriptor = () => {
    if (descriptorWritten) removeHubDescriptor(boundPort, process.pid, stateDir);
  };
  process.once('exit', removeDescriptor);
  for (const signal of ['SIGINT', 'SIGTERM'] as const) {
    process.once(signal, () => {
      removeDescriptor();
      void close().finally(() => process.exit(0));
      setTimeout(() => process.exit(0), 3000).unref();
    });
  }
  const urlHost = host === '::1' ? '[::1]' : host;
  console.log(`[TropWord Hub] Listening on http://${urlHost}:${boundPort} (workspace: ${workspace})`);
  const openBrowser = !cli.noOpen && process.env.LEX_NO_OPEN !== '1';
  if (cli.noPrintToken) {
    console.log('[TropWord Hub] Adres z jednorazowym tokenem nie jest wypisywany do dziennika; nowy adres wypisze „tropword --print-url”.');
    if (openBrowser) openInBrowser(launchUrl());
  } else {
    const url = launchUrl();
    console.log(`[TropWord Hub] Otwórz w przeglądarce (adres jednorazowy, ważny 10 min): ${url}`);
    if (openBrowser) openInBrowser(url);
  }
}

/** Starts the hub from the command line: `tsx server.ts …` below, or the prebuilt launcher `node dist/hub.mjs …`. */
export function runHubCli(): void {
  startServer().catch((err) => {
    console.error('[TropWord Hub] Fatal startup error:', err);
    process.exit(1);
  });
}

// In TropWord.mcpb this module is part of the one bundled file Node was started with, so the check below would be
// true and start a second Hub on port 3000; the bundle build defines TROPWORD_MCPB to switch it off.
if (!process.env.TROPWORD_MCPB && process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  runHubCli();
}