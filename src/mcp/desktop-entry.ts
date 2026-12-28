/**
 * Entry of the desktop bundle (TropWord.mcpb): the MCP server and the Hub in one process, no second Node.
 * Built by scripts/build-mcpb.mjs. stdout carries the MCP protocol, so everything the Hub logs goes to stderr.
 */
import fs from 'node:fs';
import { setInProcessHubLauncher } from './hub-launcher';
import { parseMcpArgs } from './hub-connection';

console.log = console.error;
console.info = console.error;
console.debug = console.error;

setInProcessHubLauncher(async ({ workspace, port, author }) => {
  const { startServer } = await import('../../server');
  await startServer([
    '--workspace', workspace, '--port', String(port), '--no-open', '--no-print-token',
    ...(author ? ['--author', author] : []),
  ]);
});

// The Hub shares this process with the MCP server: a stray rejection in it must not end the extension.
process.on('unhandledRejection', (error) => console.error('[TropWord] Nieobsłużony błąd:', error instanceof Error ? error.message : error));

// A folder that cannot be created (no access to Documents, a file in the way) must not stop the server from
// starting: the tool calls then answer with the reason.
try {
  const { workspace } = parseMcpArgs(process.argv.slice(2));
  if (workspace) fs.mkdirSync(workspace, { recursive: true });
} catch (error) {
  console.error('[TropWord] Nie przygotowano folderu z umowami:', error instanceof Error ? error.message : error);
}

// The host closes stdin when the extension stops; the in-process Hub must not keep the process alive after that.
process.stdin.once('end', () => {
  process.kill(process.pid, 'SIGTERM');
  // A Hub still starting up has not registered its own shutdown yet; unref: a clean exit does not wait for this.
  setTimeout(() => process.exit(0), 5000).unref();
});

await import('./stdio-server');
