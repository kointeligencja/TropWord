import { combinedWarningFixture } from '../../tests/helpers/pdf-warning-fixture';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import EventEmitter from 'node:events';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import type { Worker } from 'node:worker_threads';
import { derivedArtifactEnding, isDerivedArtifactName } from './file-names';
import { LexDocxHubService } from './hub-service';
import {
  PDF_WORKER_ERROR_MESSAGE,
  PDF_WORKER_SHUTDOWN_MESSAGE,
  PDF_WORKER_TIMEOUT_MESSAGE,
  setPdfTimeoutMsForTests,
  setPdfWorkerFactoryForTests,
  terminatePdfWorker,
} from './pdf-runner';
import { extractPdfPages } from '../core/pdf-text-extract';

const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readEdytorFixture = (name: string) => fs.readFile(path.join(EDYTOR_FIXTURES, name));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

async function setupWorkspace(t: TestContext, files: Record<string, Uint8Array | Buffer>, author = 'Prawnik') {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6c-hub-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  for (const [name, content] of Object.entries(files)) {
    const target = path.join(workspace, name);
    await fs.mkdir(path.dirname(target), { recursive: true });
    await fs.writeFile(target, content);
  }
  const hub = new LexDocxHubService(workspace, author);
  t.after(() => hub.close());
  return { workspace, hub };
}

class FakeWorker extends EventEmitter {
  terminated = false;
  onPost: (msg: { id: number; cleanDocxBytes: Uint8Array; options: Record<string, unknown> }) => void;
  constructor(onPost: (msg: { id: number; cleanDocxBytes: Uint8Array; options: Record<string, unknown> }) => void) {
    super();
    this.onPost = onPost;
  }
  ref() {}
  unref() {}
  postMessage(msg: { id: number; cleanDocxBytes: Uint8Array; options: Record<string, unknown> }) {
    this.onPost(msg);
  }
  async terminate() {
    this.terminated = true;
    return 0;
  }
}

test('R6c-01 .final.pdf is a derived artifact with role „PDF wersji czystej” and existing derived endings stay unchanged', async (t: TestContext) => {
  assert.equal(isDerivedArtifactName('Umowa.final.pdf'), true);
  assert.equal(isDerivedArtifactName('Umowa.FINAL.PDF'), true);
  assert.deepEqual(derivedArtifactEnding('Umowa.final.pdf'), {
    actual: '.final.pdf',
    stem: 'Umowa',
    role: 'PDF wersji czystej',
  });
  assert.deepEqual(derivedArtifactEnding('Umowa.FINAL.PDF'), {
    actual: '.FINAL.PDF',
    stem: 'Umowa',
    role: 'PDF wersji czystej',
  });

  // Additive: existing derived endings unchanged.
  assert.equal(derivedArtifactEnding('Umowa.asystent.docx')?.role, 'kopię roboczą edytora');
  assert.equal(derivedArtifactEnding('Umowa.klient.docx')?.role, 'wersję ze śledzonymi zmianami dla drugiej strony');
  assert.equal(derivedArtifactEnding('Umowa.final.docx')?.role, 'wersję czystą do podpisu');
  assert.equal(derivedArtifactEnding('Umowa.redline.docx')?.role, 'porównanie wersji (redline)');

  const umowa = await readEdytorFixture('umowa-lo.docx');
  const { hub } = await setupWorkspace(t, {
    'Umowa.docx': umowa,
    'Umowa.final.pdf': Buffer.from('%PDF-1.4\n'),
  });
  assert.deepEqual(
    hub.listWorkspaceFiles().map((f) => f.fileName),
    ['Umowa.docx'],
  );
});

test('R6c-02 exportPdf applies every clean-export blocker (foreign tracked changes, flagged „do sprawdzenia”) and never exports working copy with tracked changes or comments', async (t: TestContext) => {
  const recenzja = await readEdytorFixture('recenzja-lo.docx');
  const { workspace, hub } = await setupWorkspace(t, { 'recenzja.docx': recenzja }, 'r.pr. Anna Nowak');
  const opened = await hub.openDocument('recenzja.docx', 'review');

  // recenzja-lo.docx has open foreign changes by Jan Kowalski -> clean export blocker applies!
  const blocked = await hub.exportPdf(opened.docId, 'r.pr. Anna Nowak');
  assert.equal(blocked.ok, false);
  assert.equal(blocked.code, 'clean_export_blocked');
  assert.match(blocked.reason, /Eksport czysty \(\.final\.docx\) jest zablokowany: pozostały otwarte zmiany innych autorów/);
  assert.equal((await fs.readdir(workspace)).includes('recenzja.final.pdf'), false);

  // Now open a clean document and add an Asystent proposal with a legal citation ("do sprawdzenia") + comment.
  const umowa = await readEdytorFixture('umowa-lo.docx');
  const origHashBefore = sha256(umowa);
  const { workspace: ws2, hub: hub2 } = await setupWorkspace(t, { 'umowa.docx': umowa }, 'r.pr. Anna Nowak');
  const doc2 = await hub2.openDocument('umowa.docx', 'review');
  const targetAnchor = doc2.snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  assert.ok(targetAnchor);

  const editRes = await hub2.executeMcpTool('propose_edit', {
    docId: doc2.docId,
    anchorId: targetAnchor.anchorId,
    oldText: 'dwóch',
    newText: 'trzech (art. 471 k.c.)',
    reason: 'Wskazanie podstawy prawnej.',
  }) as { status: string; changeId?: string };
  assert.equal(editRes.status, 'applied');

  await hub2.executeMcpTool('propose_comment', {
    docId: doc2.docId,
    anchorId: targetAnchor.anchorId,
    quote: 'trzech',
    body: 'Komentarz roboczy Asystenta — nie może trafić do PDF.',
  });

  // Without confirmFlaggedAcceptance -> refused!
  const flaggedRefused = await hub2.exportPdf(doc2.docId, 'r.pr. Anna Nowak');
  assert.equal(flaggedRefused.ok, false);
  assert.equal(flaggedRefused.code, 'clean_export_blocked');
  assert.match(flaggedRefused.reason, /Eksport czysty \(\.final\.docx\) przyjąłby zmiany oznaczone jako „do sprawdzenia”/);
  assert.equal((await fs.readdir(ws2)).includes('umowa.final.pdf'), false);

  // Confirm the flagged change -> PDF is produced from the CLEAN bytes (accepted change, no comment, no Asystent).
  const snap = await hub2.executeMcpTool('inspect_document', { docId: doc2.docId }) as {
    docRevision: number;
    trackedChanges: Array<{ changeId: string; fingerprint?: string; needsVerification?: boolean }>;
  };
  const flagged = snap.trackedChanges.filter((c) => c.needsVerification);
  assert.ok(flagged.length >= 1);
  const fingerprints = Object.fromEntries(flagged.map((c) => [c.changeId, c.fingerprint!]));

  const exported = await hub2.exportPdf(doc2.docId, 'r.pr. Anna Nowak', {
    confirmFlaggedAcceptance: true,
    confirmedChangeIds: flagged.map((c) => c.changeId).sort(),
    confirmedDocRevision: snap.docRevision,
    confirmedFingerprints: fingerprints,
  });
  assert.equal(exported.ok, true);
  assert.equal(exported.outputFileName, 'umowa.final.pdf');
  assert.equal(exported.originalIntact, true);
  assert.equal(sha256(await fs.readFile(path.join(ws2, 'umowa.docx'))), origHashBefore);

  const pdfBytes = await fs.readFile(path.join(ws2, 'umowa.final.pdf'));
  const text = extractPdfPages(new Uint8Array(pdfBytes)).pages.map((p) => p.text).join('\n');
  assert.ok(text.includes('trzech (art. 471 k.c.)'), 'accepted change text must be in clean PDF');
  assert.equal(text.includes('Komentarz roboczy Asystenta'), false, 'working comments must not be in clean PDF');
  assert.equal(text.includes('Asystent'), false, 'Asystent must never leak into PDF');

  // Assert exact log sentences written by PDF export
  const logs = hub2.getSessionLogs(doc2.docId).map((l) => l.summary);
  assert.ok(
    logs.includes('Wyeksportowano umowa.final.pdf (PDF wersji czystej, liczba stron: 1, autor: r.pr. Anna Nowak).'),
    `unexpected logs: ${JSON.stringify(logs)}`,
  );
  assert.ok(
    logs.includes(
      `Przyjęto przy eksporcie PDF: ${flagged.length} (zmiany oznaczone jako „do sprawdzenia”, autor: Asystent; plik umowa.final.pdf, na potwierdzenie prawnika).`,
    ),
    `unexpected logs: ${JSON.stringify(logs)}`,
  );
});

test('R6c-02b exportPdf does not log duplicate accept decisions if .final.docx already logged the same clean state, and logs ordinary-change PDF sentence when PDF goes first', async (t: TestContext) => {
  const umowa = await readEdytorFixture('umowa-lo.docx');
  const { hub } = await setupWorkspace(t, { 'umowa.docx': umowa }, 'r.pr. Anna Nowak');
  const doc = await hub.openDocument('umowa.docx', 'review');
  const anchor = doc.snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  await hub.executeMcpTool('propose_edit', {
    docId: doc.docId,
    anchorId: anchor.anchorId,
    oldText: 'dwóch',
    newText: 'czterech',
    reason: 'Zmiana liczby egzemplarzy.',
  });

  // 1. Export .final.docx first -> logs 1 clean-export accept decision
  await hub.exportForClient(doc.docId, 'clean', 'r.pr. Anna Nowak');
  const decisionsAfterDocx = hub.getDecisionLog(doc.docId).length;
  assert.equal(decisionsAfterDocx, 1);

  // 2. Export .final.pdf at the exact same revision -> must NOT duplicate accept decisions!
  const pdfRes = await hub.exportPdf(doc.docId, 'r.pr. Anna Nowak');
  assert.equal(pdfRes.ok, true);
  assert.equal(hub.getDecisionLog(doc.docId).length, decisionsAfterDocx, 'must not duplicate clean accept decisions');

  // 3. In a fresh workspace where PDF is exported FIRST with an ordinary change -> exact log sentence asserted
  const { hub: hubFirst } = await setupWorkspace(t, { 'umowa2.docx': umowa }, 'r.pr. Anna Nowak');
  const docFirst = await hubFirst.openDocument('umowa2.docx', 'review');
  const anchorFirst = docFirst.snapshot.anchors.find((a) => a.visibleText.includes('dwóch'))!;
  await hubFirst.executeMcpTool('propose_edit', {
    docId: docFirst.docId,
    anchorId: anchorFirst.anchorId,
    oldText: 'dwóch',
    newText: 'pięciu',
    reason: 'Zmiana liczby egzemplarzy.',
  });
  const pdfFirst = await hubFirst.exportPdf(docFirst.docId, 'r.pr. Anna Nowak');
  assert.equal(pdfFirst.ok, true);
  const firstLogs = hubFirst.getSessionLogs(docFirst.docId).map((l) => l.summary);
  assert.ok(
    firstLogs.includes(
      'Przyjęto przy eksporcie PDF: 1 (zmiany bez oznaczenia „do sprawdzenia”, autor: Asystent; plik umowa2.final.pdf).',
    ),
    `unexpected logs: ${JSON.stringify(firstLogs)}`,
  );
});

test('R6c-03 exportPdf enforces Guard 1 (mutant PDF refused, no file written) and bound warningConfirmation on ARiMR via Hub (refuses stale revision, stale fingerprint, and plain booleans)', async (t: TestContext) => {
  const umowa = await readEdytorFixture('umowa-lo.docx');
  const { workspace, hub } = await setupWorkspace(t, { 'umowa.docx': umowa });
  const opened = await hub.openDocument('umowa.docx', 'review');

  // Inject a worker that returns a Guard 1 incomplete_text refusal (mutant PDF missing a paragraph)
  t.after(async () => {
    setPdfWorkerFactoryForTests(null);
    await terminatePdfWorker();
  });
  await terminatePdfWorker();
  setPdfWorkerFactoryForTests(() => new FakeWorker(function (this: FakeWorker, msg) {
    const refusal = {
      ok: false,
      code: 'incomplete_text',
      reason: 'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („UMOWA O ŚWIADCZENIE USŁUG”). Plik PDF nie został zapisany.',
      missingParagraphCount: 1,
      missingParagraphQuotes: ['UMOWA O ŚWIADCZENIE USŁUG'],
    };
    setImmediate(() => this.emit('message', { id: msg.id, result: refusal }));
  }) as unknown as Worker);

  const mutantRes = await hub.exportPdf(opened.docId);
  assert.equal(mutantRes.ok, false);
  assert.equal(mutantRes.code, 'incomplete_text');
  assert.equal(
    mutantRes.reason,
    'Odmowa zapisu PDF: w wygenerowanym pliku brakuje 1 akapitu z dokumentu („UMOWA O ŚWIADCZENIE USŁUG”). Plik PDF nie został zapisany.',
  );
  assert.equal((await fs.readdir(workspace)).includes('umowa.final.pdf'), false);

  // Restore real worker and test ARiMR end-to-end through Hub
  setPdfWorkerFactoryForTests(null);
  await terminatePdfWorker();

  const arimr = await combinedWarningFixture();
  const { workspace: wsArimr, hub: hubArimr } = await setupWorkspace(t, { 'arimr.docx': arimr });
  const docArimr = await hubArimr.openDocument('arimr.docx', 'review');

  // 1. Without token -> refused with bound warningConfirmation
  const warned = await hubArimr.exportPdf(docArimr.docId);
  assert.equal(warned.ok, false);
  assert.equal(warned.code, 'export_warnings');
  assert.deepEqual(warned.overlapPages, [1, 3, 4, 5, 6]);
  assert.ok(warned.warningConfirmation && warned.warningConfirmation.docRevision === docArimr.docRevision);
  assert.equal((await fs.readdir(wsArimr)).includes('arimr.final.pdf'), false);

  // 2. Invalid warningConfirmation object -> invalid_request with exact Polish sentence
  const invalidToken = await hubArimr.exportPdf(docArimr.docId, undefined, {
    warningConfirmation: { fingerprint: '', docRevision: 1, docId: docArimr.docId, cleanContentSha256: 'a'.repeat(64) },
  });
  assert.equal(invalidToken.ok, false);
  assert.equal(invalidToken.code, 'invalid_request');
  assert.equal(
    invalidToken.reason,
    'Pole warningConfirmation eksportu PDF musi być obiektem z polami fingerprint, docId, cleanContentSha256 (tekst) i docRevision (liczba całkowita).',
  );

  // 3. Stale docRevision -> refused with exact Polish sentence naming both revisions
  const staleRev = await hubArimr.exportPdf(docArimr.docId, undefined, {
    warningConfirmation: {
      ...warned.warningConfirmation!,
      docRevision: docArimr.docRevision + 99,
    },
  });
  assert.equal(staleRev.ok, false);
  assert.equal(staleRev.code, 'stale_warning_confirmation');
  assert.equal(
    staleRev.reason,
    `Dokument zmienił się po potwierdzeniu ostrzeżeń PDF (wersja potwierdzona: ${docArimr.docRevision + 99}, bieżąca: ${docArimr.docRevision}). Sprawdź ostrzeżenia i potwierdź ponownie.`,
  );

  // 4. Stale fingerprint -> refused with exact Polish sentence
  const staleFp = await hubArimr.exportPdf(docArimr.docId, undefined, {
    warningConfirmation: {
      ...warned.warningConfirmation!,
      fingerprint: 'b'.repeat(64),
    },
  });
  assert.equal(staleFp.ok, false);
  assert.equal(staleFp.code, 'stale_warning_confirmation');
  assert.equal(
    staleFp.reason,
    'Ostrzeżenia eksportu PDF zmieniły się po potwierdzeniu. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  );

  // 5. Exact bound token -> saves and logs exact "(zapisano z potwierdzonymi ostrzeżeniami: 2)" sentence
  const saved = await hubArimr.exportPdf(docArimr.docId, undefined, {
    warningConfirmation: warned.warningConfirmation,
  });
  assert.equal(saved.ok, true);
  assert.equal(saved.outputFileName, 'arimr.final.pdf');
  assert.equal(saved.pageCount, 7);
  assert.equal((await fs.readdir(wsArimr)).includes('arimr.final.pdf'), true);
  const arimrLogs = hubArimr.getSessionLogs(docArimr.docId).map((l) => l.summary);
  assert.ok(
    arimrLogs.includes(
      'Wyeksportowano arimr.final.pdf (PDF wersji czystej, liczba stron: 7, autor: Prawnik) (zapisano z potwierdzonymi ostrzeżeniami: 2).',
    ),
    `unexpected logs: ${JSON.stringify(arimrLogs)}`,
  );
});

test('R6c-03b warningConfirmation is bound to docId and cleanContentSha256 (blocks replay across two documents with identical warnings and revision)', async (t: TestContext) => {
  const arimr = await combinedWarningFixture();
  const { workspace, hub } = await setupWorkspace(t, {
    'arimr-a.docx': arimr,
    'arimr-b.docx': arimr,
  });
  const docA = await hub.openDocument('arimr-a.docx', 'review');
  const docB = await hub.openDocument('arimr-b.docx', 'review');
  assert.notEqual(docA.docId, docB.docId);
  assert.equal(docA.snapshot.docRevision, docB.snapshot.docRevision);

  const warnedA = await hub.exportPdf(docA.docId);
  assert.equal(warnedA.ok, false);
  assert.equal(warnedA.code, 'export_warnings');
  assert.ok(warnedA.warningConfirmation);

  // Token must carry docId and cleanContentSha256 in addition to fingerprint and docRevision
  const tokenA = warnedA.warningConfirmation as unknown as Record<string, unknown>;
  assert.equal(tokenA.docId, docA.docId, 'warningConfirmation must bind to docId');
  assert.equal(typeof tokenA.cleanContentSha256, 'string', 'warningConfirmation must bind to cleanContentSha256');
  assert.match(String(tokenA.cleanContentSha256), /^[0-9a-f]{64}$/);

  // Replaying docA's token on docB (same warnings, same docRevision!) must be refused!
  const replayOnB = await hub.exportPdf(docB.docId, undefined, {
    warningConfirmation: warnedA.warningConfirmation,
  });
  assert.equal(replayOnB.ok, false, 'replaying docA warningConfirmation on docB must be refused');
  assert.equal(replayOnB.code, 'stale_warning_confirmation');
  assert.equal(
    replayOnB.reason,
    'Potwierdzenie ostrzeżeń PDF dotyczy innego dokumentu. Sprawdź ostrzeżenia tego dokumentu i potwierdź ponownie.',
  );
  assert.equal((await fs.readdir(workspace)).includes('arimr-b.final.pdf'), false);

  // Tampering with cleanContentSha256 on docA's own token must also be refused!
  const tamperedHash = await hub.exportPdf(docA.docId, undefined, {
    warningConfirmation: {
      ...warnedA.warningConfirmation,
      cleanContentSha256: '0'.repeat(64),
    },
  });
  assert.equal(tamperedHash.ok, false, 'mismatched cleanContentSha256 must be refused');
  assert.equal(tamperedHash.code, 'stale_warning_confirmation');
  assert.equal(
    tamperedHash.reason,
    'Treść czystej wersji dokumentu zmieniła się po potwierdzeniu ostrzeżeń PDF. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  );
  assert.equal((await fs.readdir(workspace)).includes('arimr-a.final.pdf'), false);

  // Valid token for docA succeeds on docA
  const okA = await hub.exportPdf(docA.docId, undefined, {
    warningConfirmation: warnedA.warningConfirmation,
  });
  assert.equal(okA.ok, true);
  assert.equal((await fs.readdir(workspace)).includes('arimr-a.final.pdf'), true);
});

test('R6c-04 exportPdf refuses overwrite without flag and refuses symlink or directory target even with overwrite: true', async (t: TestContext) => {
  const umowa = await readEdytorFixture('umowa-lo.docx');
  const { workspace, hub } = await setupWorkspace(t, {
    'umowa.docx': umowa,
    'Wazne.docx': Buffer.from('NIE NADPISUJ'),
  });
  const opened = await hub.openDocument('umowa.docx', 'review');

  // 1. First export succeeds
  const first = await hub.exportPdf(opened.docId);
  assert.equal(first.ok, true);
  assert.equal(first.outputFileName, 'umowa.final.pdf');

  // 2. Second export without overwrite -> refused with exact sentence
  const collision = await hub.exportPdf(opened.docId);
  assert.equal(collision.ok, false);
  assert.equal(collision.code, 'output_exists');
  assert.equal(
    collision.reason,
    'Plik „umowa.final.pdf” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowy plik PDF.',
  );

  // 3. With overwrite: true -> succeeds
  const overwritten = await hub.exportPdf(opened.docId, undefined, { overwrite: true });
  assert.equal(overwritten.ok, true);

  // 4. Replace umowa.final.pdf with a symlink -> refused even with overwrite: true; target untouched!
  const pdfPath = path.join(workspace, 'umowa.final.pdf');
  await fs.unlink(pdfPath);
  await fs.symlink(path.join(workspace, 'Wazne.docx'), pdfPath);

  const symRefused = await hub.exportPdf(opened.docId, undefined, { overwrite: true });
  assert.equal(symRefused.ok, false);
  assert.equal(symRefused.code, 'unsafe_output_path');
  assert.equal(
    symRefused.reason,
    'Odmowa zapisu: „umowa.final.pdf” jest dowiązaniem symbolicznym; nie zapisano pliku wynikowego, aby nie nadpisać innego pliku. Usuń lub zmień nazwę tego dowiązania.',
  );
  assert.equal((await fs.readFile(path.join(workspace, 'Wazne.docx'), 'utf8')), 'NIE NADPISUJ');
  assert.equal((await fs.lstat(pdfPath)).isSymbolicLink(), true);

  // 5. Replace umowa.final.pdf with a directory -> refused even with overwrite: true!
  await fs.unlink(pdfPath);
  await fs.mkdir(pdfPath);
  const dirRefused = await hub.exportPdf(opened.docId, undefined, { overwrite: true });
  assert.equal(dirRefused.ok, false);
  assert.equal(dirRefused.code, 'unsafe_output_path');
  assert.equal(
    dirRefused.reason,
    'Odmowa zapisu: „umowa.final.pdf” nie jest zwykłym plikiem (np. jest katalogiem); nie zapisano pliku wynikowego.',
  );
});

test('R6c-05 PDF worker timeout, error sanitization, and hub shutdown return exact Polish sentences and never write output', async (t: TestContext) => {
  const umowa = await readEdytorFixture('umowa-lo.docx');
  const { workspace, hub } = await setupWorkspace(t, { 'umowa.docx': umowa });
  const opened = await hub.openDocument('umowa.docx', 'review');

  t.after(async () => {
    setPdfTimeoutMsForTests(null);
    setPdfWorkerFactoryForTests(null);
    await terminatePdfWorker();
  });

  // 1. Timeout
  await terminatePdfWorker();
  setPdfTimeoutMsForTests(80);
  let hungWorker: FakeWorker | null = null;
  setPdfWorkerFactoryForTests(() => {
    hungWorker = new FakeWorker(() => {
      // intentionally never responds
    });
    return hungWorker as unknown as Worker;
  });

  const timedOut = await hub.exportPdf(opened.docId);
  assert.equal(timedOut.ok, false);
  assert.equal(timedOut.code, 'pdf_engine_failed');
  assert.equal(timedOut.reason, 'Eksport PDF przekroczył limit czasu i został przerwany. Spróbuj ponownie.');
  assert.equal(timedOut.reason, PDF_WORKER_TIMEOUT_MESSAGE);
  assert.equal(hungWorker!.terminated, true);
  assert.equal((await fs.readdir(workspace)).includes('umowa.final.pdf'), false);

  // 2. Worker error (must NOT leak raw English/stack message)
  setPdfTimeoutMsForTests(null);
  setPdfWorkerFactoryForTests(() => new FakeWorker(function (this: FakeWorker) {
    setImmediate(() => this.emit('error', new Error('ENOENT /secret/path/internal.js')));
  }) as unknown as Worker);

  const errored = await hub.exportPdf(opened.docId);
  assert.equal(errored.ok, false);
  assert.equal(errored.code, 'pdf_engine_failed');
  assert.equal(errored.reason, 'Wystąpił wewnętrzny błąd silnika eksportu PDF. Spróbuj ponownie.');
  assert.equal(errored.reason, PDF_WORKER_ERROR_MESSAGE);
  assert.equal(errored.reason.includes('/secret/'), false);

  // 3. Shutdown while export is in-flight
  let inFlightResolve: (() => void) | null = null;
  const started = new Promise<void>((r) => {
    inFlightResolve = r;
  });
  setPdfWorkerFactoryForTests(() => new FakeWorker(() => {
    inFlightResolve?.();
  }) as unknown as Worker);

  const inflightPromise = hub.exportPdf(opened.docId);
  await started;
  await hub.close();
  const shutRes = await inflightPromise;
  assert.equal(shutRes.ok, false);
  assert.equal(shutRes.code, 'pdf_engine_failed');
  assert.equal(shutRes.reason, 'Eksport PDF został przerwany podczas zamykania Huba.');
  assert.equal(shutRes.reason, PDF_WORKER_SHUTDOWN_MESSAGE);
  assert.equal((await fs.readdir(workspace)).includes('umowa.final.pdf'), false);
});
