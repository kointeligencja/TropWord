/** The window's error screen and the log say why a one-time address did not sign in, and never show the token. */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { createServer } from '../../server';

test('a refused one-time token is named: used, unknown, malformed, expired; the token is never logged', async (t) => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'tropword-signin-'));
  const logged: string[] = [];
  t.mock.method(console, 'error', (...args: unknown[]) => { logged.push(args.join(' ')); });
  const exchange = async (hub: Awaited<ReturnType<typeof createServer>>, token: string, origin?: string) => {
    const base = new URL(hub.launchUrl()).origin;
    const res = await fetch(`${base}/api/auth/exchange`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin ?? base },
      body: JSON.stringify({ token }),
    });
    return { status: res.status, reason: ((await res.json()) as { reason?: string }).reason };
  };
  const tokenOf = (url: string) => url.split('#token=')[1]!;

  const hub = await createServer({ workspace: dir, stateDir: path.join(dir, '..', `${path.basename(dir)}-state`), port: 0, serveUi: false });
  t.after(async () => { await hub.close(); await fs.rm(dir, { recursive: true, force: true }); });
  const token = tokenOf(hub.launchUrl());
  assert.equal((await exchange(hub, token)).status, 200);
  assert.deepEqual(await exchange(hub, token), { status: 401, reason: 'used' });
  assert.deepEqual(await exchange(hub, 'a'.repeat(64)), { status: 401, reason: 'unknown' });
  assert.deepEqual(await exchange(hub, '[ukryto]'), { status: 401, reason: 'malformed' });
  const unused = tokenOf(hub.launchUrl());
  assert.equal((await exchange(hub, unused, 'http://evil.example')).status, 403);

  const short = await createServer({ workspace: dir, stateDir: path.join(dir, '..', `${path.basename(dir)}-state2`), port: 0, serveUi: false, launchTokenTtlMs: 5 });
  t.after(() => short.close());
  const stale = tokenOf(short.launchUrl());
  await new Promise((resolve) => setTimeout(resolve, 30));
  assert.deepEqual(await exchange(short, stale), { status: 401, reason: 'expired' });

  for (const why of ['used', 'unknown', 'malformed', 'expired', 'refused']) {
    assert.ok(logged.some((line) => line.includes(`Odrzucono logowanie okna: ${why}`)), why);
  }
  for (const secret of [token, unused, stale]) assert.ok(!logged.join('\n').includes(secret));
});
