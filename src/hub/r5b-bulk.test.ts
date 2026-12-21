/**
 * R5b (performance): on folio a bulk decision by author is ONE engine step (one save, one scope guard over all its
 * paragraphs, one post-condition for the whole set), not one step per change. The result must be the document the
 * same decisions give one by one; another author's change stays as it was; when the one step is refused, the changes
 * are decided one by one as before. Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { FolioDocxReviewer } from '@stll/folio-core/server';
import { LexDocxHubService } from './hub-service';
import type { DocumentSnapshot } from '../core/types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const BODY = [
  '<w:p><w:r><w:t>Pierwszy akapit umowy o dzieło.</w:t></w:r></w:p>',
  '<w:p><w:r><w:t xml:space="preserve">Drugi akapit </w:t></w:r><w:ins w:id="7" w:author="Jan Kowalski" w:date="2024-01-01T00:00:00Z"><w:r><w:t>cudzy dopisek</w:t></w:r></w:ins><w:r><w:t xml:space="preserve"> umowy.</w:t></w:r></w:p>',
  '<w:p><w:r><w:t>Trzeci akapit z wynagrodzeniem.</w:t></w:r></w:p>',
  '<w:p><w:r><w:t>Czwarty akapit o terminach.</w:t></w:r></w:p>',
].join('');

async function open(t: TestContext) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${W}><w:body>${BODY}</w:body></w:document>`);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5b-bulk-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Zbiorczo.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const doc = await hub.openDocument('Zbiorczo.docx');
  for (const [anchorId, oldText, newText] of [['p_001', 'dzieło', 'świadczenie usług'], ['p_003', 'wynagrodzeniem', 'zapłatą'], ['p_004', 'terminach', 'datach']]) {
    const result = await hub.executeMcpTool('propose_edit', { docId: doc.docId, anchorId, oldText, newText, reason: 'Próba' }) as { status: string; reason?: string };
    assert.equal(result.status, 'applied', result.reason);
  }
  return { hub, docId: doc.docId };
}

const inspect = async (hub: LexDocxHubService, docId: string) => await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;
const state = (snapshot: DocumentSnapshot) => ({
  texts: snapshot.anchors.map((anchor) => anchor.visibleText),
  changes: snapshot.trackedChanges.map((change) => `${change.author}|${change.oldText}|${change.newText}`).sort(),
});

for (const action of ['reject', 'accept'] as const) {
  test(`[folio] R5b bulk ${action} by author is one engine step and gives the document of the decisions one by one`, async (t) => {
    const bulk = await open(t);
    const single = await open(t);
    const saves = { count: 0 };
    const save = FolioDocxReviewer.prototype.save;
    FolioDocxReviewer.prototype.save = function (this: FolioDocxReviewer, ...args: Parameters<typeof save>) {
      saves.count += 1;
      return save.apply(this, args);
    };
    let result: { count: number; decisionMessage: string };
    try {
      const outcome = action === 'reject' ? await bulk.hub.rejectAllChanges(bulk.docId, 'Asystent') : await bulk.hub.acceptAllChanges(bulk.docId, 'Asystent');
      result = { count: 'rejectedCount' in outcome ? outcome.rejectedCount : outcome.acceptedCount, decisionMessage: outcome.decisionMessage };
    } finally {
      FolioDocxReviewer.prototype.save = save;
    }
    assert.equal(result.count, 3, result.decisionMessage);
    assert.equal(saves.count, 1, 'one save for the whole bulk decision');
    for (const change of (await inspect(single.hub, single.docId)).trackedChanges.filter((listed) => listed.author === 'Asystent')) {
      assert.equal((await single.hub.resolveChange(single.docId, change.changeId, action)).result.status, 'applied');
    }
    const after = state(await inspect(bulk.hub, bulk.docId));
    assert.deepEqual(after, state(await inspect(single.hub, single.docId)));
    assert.deepEqual(after.changes, ['Jan Kowalski||cudzy dopisek']);
  });
}

test('[folio] R5b-B when folio throws while resolving the set together, the step returns and the changes are decided one by one', async (t) => {
  const { hub, docId } = await open(t);
  const proto = FolioDocxReviewer.prototype;
  const resolveChanges = proto.resolveChanges;
  let thrown = 0;
  proto.resolveChanges = function (...args) {
    // Fail after a successful batch to exercise rollback of an already changed reviewer.
    const result = resolveChanges.apply(this, args);
    if (result.status !== 'resolved') return result;
    if (thrown > 0) return result;
    thrown += 1;
    throw new Error('próba: przerwane rozstrzyganie');
  };
  let result: Awaited<ReturnType<LexDocxHubService['rejectAllChanges']>>;
  try {
    result = await hub.rejectAllChanges(docId, 'Asystent');
  } finally {
    proto.resolveChanges = resolveChanges;
  }
  assert.equal(thrown, 1);
  assert.equal(result.rejectedCount, 3, result.decisionMessage);
  const after = state(await inspect(hub, docId));
  assert.deepEqual(after.changes, ['Jan Kowalski||cudzy dopisek']);
  assert.deepEqual(after.texts, ['Pierwszy akapit umowy o dzieło.', 'Drugi akapit cudzy dopisek umowy.', 'Trzeci akapit z wynagrodzeniem.', 'Czwarty akapit o terminach.']);
});

test('[folio] R5b when the one bulk step is refused, the changes are decided one by one as before', async (t) => {
  const { hub, docId } = await open(t);
  const session = (hub as unknown as { sessions: Map<string, Record<string, unknown>> }).sessions.get(docId)!;
  const commitDecisions = session.commitDecisions as (plans: unknown[], action: string) => Promise<string | null>;
  let refusedBulk = 0;
  session.commitDecisions = function (this: unknown, plans: unknown[], action: string) {
    if (plans.length > 1) {
      refusedBulk += 1;
      return Promise.resolve('nie zastosowano: próba odmowy kroku zbiorczego.');
    }
    return commitDecisions.call(this, plans, action);
  };
  const result = await hub.rejectAllChanges(docId, 'Asystent');
  assert.equal(refusedBulk, 1);
  assert.equal(result.rejectedCount, 3, result.decisionMessage);
  assert.deepEqual(state(await inspect(hub, docId)).changes, ['Jan Kowalski||cudzy dopisek']);
});

for (const action of ['reject', 'accept'] as const) {
  test(`[folio] R5b canary: a bulk ${action} resolves all three changes through one public decision`, async (t) => {
    const { hub, docId } = await open(t);
    const proto = FolioDocxReviewer.prototype;
    const resolveChanges = proto.resolveChanges;
    const seen: Array<{ decision: string; status: string; pending: number }> = [];
    proto.resolveChanges = function (...args) {
      const result = resolveChanges.apply(this, args);
      const pending = this.getChanges().filter((change) => change.author === 'Asystent').length;
      seen.push({ decision: args[1], status: result.status, pending });
      return result;
    };
    try {
      const outcome = action === 'reject' ? await hub.rejectAllChanges(docId, 'Asystent') : await hub.acceptAllChanges(docId, 'Asystent');
      assert.equal('rejectedCount' in outcome ? outcome.rejectedCount : outcome.acceptedCount, 3, outcome.decisionMessage);
    } finally {
      proto.resolveChanges = resolveChanges;
    }
    assert.deepEqual(seen, [{ decision: action, status: 'resolved', pending: 0 }]);
  });
}
