import type express from 'express';
import type { LexDocxHubService } from '../../hub/hub-service';
import type { BrowserSessions } from '../browser-sessions';

/** Shared dependencies of the HTTP route registrars (`registerXRoutes(ctx)`). */
export interface ServerRouteContext {
  app: express.Express;
  hub: LexDocxHubService;
  requireAuth: express.RequestHandler;
  /** PR4: stamps an HTTP answer carrying a snapshot with the `stateSeq`/`hubEpoch` of the `doc:state` emitted for it. */
  withStateStamp: <T extends object>(out: T) => T & { stateSeq?: number; hubEpoch?: string };
  defaultAuthor: string;
  sessionToken: string;
  getPort: () => number;
  mcpBinPath: string;
  launchUrl: () => string;
  /** Editor windows connected right now (WebSocket). */
  connectedWindows: () => number;
  sessions: BrowserSessions;
  isAllowedOrigin: (value: string | undefined) => boolean;
}
