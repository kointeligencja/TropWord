/**
 * Desktop bundle (.mcpb): the lawyer has no terminal, so the editor window has to open, and come back, by itself.
 * After a successful tool call that has something to show, the window is opened when none is connected to the Hub.
 */
import type { HubDescriptor } from '../hub/discovery';
import { openInBrowser } from '../hub/open-browser';
import { hubBaseUrl, requestLaunchUrl } from './hub-connection';

type HubToolCaller = (tool: string, args: Record<string, unknown>) => Promise<unknown>;

const TOOLS_WITH_SOMETHING_TO_SEE = new Set([
  'open_document', 'propose_edit', 'propose_insert_paragraph', 'propose_comment', 'propose_batch', 'apply_typography',
]);
/** A window that was just opened needs a moment to connect; do not open a second one meanwhile. */
const REOPEN_AFTER_MS = 20_000;

export interface DesktopWindowDeps {
  resolveHub: () => Promise<HubDescriptor>;
  countWindows?: (hub: HubDescriptor) => Promise<number>;
  launchUrl?: (hub: HubDescriptor) => Promise<string>;
  open?: (url: string) => void;
  now?: () => number;
}

export async function countHubWindows(hub: HubDescriptor): Promise<number> {
  const response = await fetch(`${hubBaseUrl(hub)}/api/windows`, {
    headers: { 'X-LexDocx-Token': hub.token }, signal: AbortSignal.timeout(2000),
  });
  if (!response.ok) throw new Error(`HTTP ${response.status}`);
  return Number(((await response.json()) as { count?: unknown }).count) || 0;
}

export function withDesktopWindow(call: HubToolCaller, {
  resolveHub, countWindows = countHubWindows, launchUrl = requestLaunchUrl, open = openInBrowser, now = Date.now,
}: DesktopWindowDeps): HubToolCaller {
  let openedAt = -Infinity;
  return async (tool, args) => {
    const result = await call(tool, args);
    const refused = (result as { status?: unknown } | null)?.status === 'rejected';
    if (refused || !TOOLS_WITH_SOMETHING_TO_SEE.has(tool) || now() - openedAt < REOPEN_AFTER_MS) return result;
    try {
      const hub = await resolveHub();
      if (await countWindows(hub) === 0) {
        openedAt = now();
        open(await launchUrl(hub));
      }
    } catch (error) {
      // The tool call itself succeeded; a window that did not open must never turn it into a failure.
      console.error(`[TropWord] Nie otwarto okna edytora: ${error instanceof Error ? error.message : error}`);
    }
    return result;
  };
}
