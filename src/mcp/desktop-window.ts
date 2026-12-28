/**
 * Desktop bundle (.mcpb): the lawyer has no terminal, so the editor window has to open, and come back, by itself.
 * After a tool call that has something to show (and after any open_document), the window is opened when none is connected to the Hub.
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
  // Parallel tool calls share one attempt; only a window that really was opened starts the pause.
  let opening: Promise<void> | undefined;
  const openIfNone = async () => {
    try {
      const hub = await resolveHub();
      if (await countWindows(hub) === 0) {
        open(await launchUrl(hub));
        openedAt = now();
      }
    } catch (error) {
      // A window that did not open must never turn the tool call into a failure.
      console.error(`[TropWord] Nie otwarto okna edytora: ${error instanceof Error ? error.message : error}`);
    }
  };
  const show = async (tool: string) => {
    if (!TOOLS_WITH_SOMETHING_TO_SEE.has(tool) || now() - openedAt < REOPEN_AFTER_MS) return;
    opening ??= openIfNone().finally(() => { opening = undefined; });
    await opening;
  };
  return async (tool, args) => {
    // open_document opens the window whatever the outcome: after „file not found” (a fresh install with an empty
    // folder) the window is where the lawyer sees the folder, its files and what to do next.
    let result: unknown;
    try {
      result = await call(tool, args);
    } catch (error) {
      if (tool === 'open_document') await show(tool);
      throw error;
    }
    if (tool === 'open_document' || (result as { status?: unknown } | null)?.status !== 'rejected') await show(tool);
    return result;
  };
}
