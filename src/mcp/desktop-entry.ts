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

const { workspace } = parseMcpArgs(process.argv.slice(2));
if (workspace) fs.mkdirSync(workspace, { recursive: true });

// The host closes stdin when the extension stops; the in-process Hub must not keep the process alive after that.
process.stdin.once('end', () => process.kill(process.pid, 'SIGTERM'));

await import('./stdio-server');
