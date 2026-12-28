/** Desktop bundle (.mcpb): the editor window opens by itself, and comes back after the lawyer closes the tab. */
import assert from 'node:assert/strict';
import test from 'node:test';
import type { HubDescriptor } from '../hub/discovery';
import { withDesktopWindow } from './desktop-window';

const hub = { port: 1, token: 't' } as HubDescriptor;
function setup(result: unknown = { status: 'applied' }) {
  const state = { windows: 0, now: 0, opened: [] as string[] };
  const call = withDesktopWindow(async () => result, {
    resolveHub: async () => hub,
    countWindows: async () => state.windows,
    launchUrl: async () => `http://x/${state.opened.length + 1}`,
    open: (url) => { state.opened.push(url); },
    now: () => state.now,
  });
  return { state, call };
}

test('opens the window once, not again while it is connecting or connected, and again after it was closed', async () => {
  const { state, call } = setup();
  await call('open_document', {});
  await call('propose_edit', {});
  assert.deepEqual(state.opened, ['http://x/1'], 'the second call comes before the new window has connected');
  state.windows = 1; state.now = 60_000;
  await call('propose_edit', {});
  assert.equal(state.opened.length, 1, 'a connected window stays the only one');
  state.windows = 0;
  await call('open_document', {});
  assert.deepEqual(state.opened, ['http://x/1', 'http://x/2']);
});

test('reading or a refused proposal opens nothing', async () => {
  const reading = setup();
  await reading.call('inspect_document', {});
  assert.equal(reading.state.opened.length, 0);
  const refused = setup({ status: 'rejected', reason: 'nie' });
  await refused.call('propose_edit', {});
  assert.equal(refused.state.opened.length, 0);
});

test('a refused open_document still shows the window, so a fresh install sees its empty folder', async () => {
  const { state, call } = setup({ status: 'rejected', reason: 'Nie znaleziono pliku' });
  await call('open_document', {});
  assert.equal(state.opened.length, 1);
});

test('a window that cannot be opened never fails the tool call', async () => {
  const call = withDesktopWindow(async () => ({ status: 'applied' }), {
    resolveHub: async () => hub, countWindows: async () => { throw new Error('brak połączenia'); },
  });
  assert.deepEqual(await call('open_document', {}), { status: 'applied' });
});

test('parallel calls open one window; a failed attempt does not delay the next one', async () => {
  const parallel = setup();
  await Promise.all([parallel.call('propose_edit', {}), parallel.call('open_document', {})]);
  assert.equal(parallel.state.opened.length, 1);
  let attempts = 0;
  const flaky = withDesktopWindow(async () => ({}), {
    resolveHub: async () => hub, countWindows: async () => 0,
    launchUrl: async () => { attempts += 1; if (attempts === 1) throw new Error('brak połączenia'); return 'http://x/'; },
    open: () => {}, now: () => 0,
  });
  await flaky('open_document', {});
  await flaky('open_document', {});
  assert.equal(attempts, 2);
});
