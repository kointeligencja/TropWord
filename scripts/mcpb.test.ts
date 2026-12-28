/** The bundled extension as Claude Desktop runs it: one Hub, one window, on a folder with no documents. */
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { Client } from '@modelcontextprotocol/client';
import { StdioClientTransport } from '@modelcontextprotocol/client/stdio';

const root = path.resolve(import.meta.dirname, '..');

test('TropWord.mcpb: a first open_document opens exactly one window and no second Hub', { skip: process.platform === 'win32' }, async (t) => {
  // The real path, as in Claude's extension folder: behind a symlink (macOS /var) a module's URL never equals argv[1].
  const dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-mcpb-')));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const [stage, ui, bin, state, opened] = ['stage', 'ui', 'bin', 'state', 'opened.txt'].map((name) => path.join(dir, name));
  for (const made of [ui, bin, state]) fs.mkdirSync(made!);
  fs.writeFileSync(path.join(ui!, 'index.html'), '<!doctype html><title>TropWord</title>');
  // Stand-ins for the system browser openers: they only record the address.
  for (const name of ['open', 'xdg-open']) {
    fs.writeFileSync(path.join(bin!, name), `#!/bin/sh\necho "$1" >> "${opened}"\n`, { mode: 0o755 });
  }
  const built = spawnSync(process.execPath, [path.join(root, 'scripts', 'build-mcpb.mjs'), '--stage', stage!, '--ui', ui!, '--no-pack'], { encoding: 'utf8' });
  assert.equal(built.status, 0, built.stderr);

  const env = { PATH: `${bin}${path.delimiter}${process.env.PATH}`, HOME: dir, LEX_HUB_STATE_DIR: state! };
  const client = new Client({ name: 'mcpb-test', version: '1' });
  await client.connect(new StdioClientTransport({
    command: process.execPath,
    args: [path.join(stage!, 'dist', 'tropword.mjs'), '--workspace', path.join(dir, 'umowy'), '--author', 'r.pr. Test'],
    env,
    stderr: 'ignore',
  }));
  t.after(() => client.close());
  const answer = await client.callTool({ name: 'open_document', arguments: { filePath: 'Brak.docx' } });
  assert.doesNotMatch(JSON.stringify(answer), /token=/);
  // The opener is a separate process: wait for its line, then a moment more for a window that should not come.
  for (let waited = 0; !fs.existsSync(opened!) && waited < 20_000; waited += 100) await new Promise((resolve) => setTimeout(resolve, 100));
  await new Promise((resolve) => setTimeout(resolve, 1500));

  const addresses = fs.readFileSync(opened!, 'utf8').trim().split('\n');
  assert.equal(addresses.length, 1, 'one window');
  const hubs = fs.readdirSync(state!).filter((name) => /^hub-\d+\.json$/.test(name));
  assert.deepEqual(hubs, [`hub-${new URL(addresses[0]!).port}.json`], 'one Hub');
});
