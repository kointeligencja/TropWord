/**
 * How the MCP server starts a Hub when none runs. By default it spawns a detached `node` process (hub-connection.ts).
 * A desktop bundle (.mcpb) cannot do that: Claude Desktop runs it in its built-in Node, which refuses to start itself
 * again. desktop-entry.ts registers a launcher here that runs the Hub inside the MCP process instead.
 */
export interface HubLaunchRequest {
  workspace: string;
  port: number;
  author?: string;
}

export type HubLauncher = (request: HubLaunchRequest) => Promise<void>;

let launcher: HubLauncher | undefined;

export function setInProcessHubLauncher(next: HubLauncher | undefined): void {
  launcher = next;
}

export function inProcessHubLauncher(): HubLauncher | undefined {
  return launcher;
}
