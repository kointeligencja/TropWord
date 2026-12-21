import type express from 'express';
import type { ServerRouteContext } from './route-context';

export function registerAuthRoutes({ app, hub, requireAuth, sessionToken, getPort, mcpBinPath, launchUrl, connectedWindows, sessions, isAllowedOrigin }: ServerRouteContext): void {
  const currentAuthor = () => (hub.isAuthorConfigured() ? hub.defaultAuthor : '');

  app.post('/api/auth/exchange', (req, res) => {
    const supplied = typeof req.body?.token === 'string' ? req.body.token : '';
    if (!supplied || !sessions.consumeLaunchToken(supplied)) {
      res.status(401).json({
        error: 'Nieprawidłowy lub zużyty token startowy. Otwórz adres wypisany przez Hub przy starcie (zawiera #token=…).',
      });
      return;
    }
    sessions.setSessionCookie(res, sessions.newBrowserSession());
    res.json({
      ok: true,
      token: sessionToken,
      author: currentAuthor(),
      authorConfigured: hub.isAuthorConfigured(),
      workspaceDir: hub.realWorkspaceDir,
      hubPort: getPort(),
      mcpBinPath,
    });
  });

  // Page reload / second tab: only a caller that already holds the session cookie gets the token back.
  const bootstrap: express.RequestHandler = (req, res) => {
    if (!isAllowedOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Wymagany jest nagłówek Origin lokalnego Huba.' });
      return;
    }
    const session = sessions.cookieSession(req.headers);
    if (!session) {
      res.status(401).json({
        error: 'Brak sesji. Otwórz adres wypisany przez Hub przy starcie (zawiera #token=…).',
      });
      return;
    }
    sessions.setSessionCookie(res, session);
    res.json({
      ok: true,
      token: sessionToken,
      author: currentAuthor(),
      authorConfigured: hub.isAuthorConfigured(),
      workspaceDir: hub.realWorkspaceDir,
      hubPort: getPort(),
      mcpBinPath,
    });
  };
  app.get('/api/auth/bootstrap', bootstrap);
  app.post('/api/auth/bootstrap', bootstrap);

  // Fresh one-time browser URL for a caller that already holds the session token (e.g. `lex-docx-mcp --print-url`).
  app.post('/api/auth/launch', requireAuth, (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.json({ ok: true, url: launchUrl() });
  });

  // How many editor windows are connected (the desktop bundle reopens the window when there is none).
  app.get('/api/windows', requireAuth, (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.json({ ok: true, count: connectedWindows() });
  });

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, service: 'lex-docx-mcp-hub', port: getPort() });
  });

}
