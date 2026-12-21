import { combinedWarningFixture } from '../../tests/helpers/pdf-warning-fixture';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';

const TOKEN = 'f'.repeat(64);
const EDYTOR_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const WORD_FIXTURES = path.resolve(process.cwd(), 'tests/fixtures/word');
const readEdytorFixture = (name: string) => fs.readFile(path.join(EDYTOR_FIXTURES, name));
const readWordFixture = (name: string) => fs.readFile(path.join(WORD_FIXTURES, name));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

async function startPdfServer(t: TestContext, files: Record<string, Uint8Array | Buffer>, author = 'Prawnik') {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6c-route-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  for (const [name, content] of Object.entries(files)) {
    const target = path.join(workspace, name);
    await fs.mkdir(path.dirname(target), { recursive: true });
    await fs.writeFile(target, content);
  }
  const srv = await createServer({ workspace, token: TOKEN, author, port: 0, serveUi: false });
  t.after(srv.close);
  const address = srv.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  return { workspace, origin, port: address.port, srv };
}

async function openDoc(origin: string, filePath: string): Promise<string> {
  const res = await fetch(`${origin}/api/documents/open`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ filePath, mode: 'review' }),
  });
  assert.equal(res.status, 200);
  const body = await res.json();
  return body.docId as string;
}

test('R6c-S1 POST /api/export-pdf and PDF download enforce the same auth/CSRF rules as other routes and serve application/pdf with RFC 5987 filename', async (t: TestContext) => {
  const umowa = await readEdytorFixture('umowa-lo.docx');
  const { workspace, origin, port, srv } = await startPdfServer(t, { 'Umowa_główna.docx': umowa });
  const docId = await openDoc(origin, 'Umowa_główna.docx');

  // Obtain genuine browser session cookie
  const launchToken = srv.issueLaunchToken();
  const exchanged = await fetch(`${origin}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin },
    body: JSON.stringify({ token: launchToken }),
  });
  assert.equal(exchanged.status, 200);
  const sessionCookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];

  // 1. No auth -> 401
  assert.equal(
    (await fetch(`${origin}/api/export-pdf`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin },
      body: JSON.stringify({ docId }),
    })).status,
    401,
  );

  // 2. Cookie alone (CSRF protection on POST mutations) -> 401
  assert.equal(
    (await fetch(`${origin}/api/export-pdf`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, Cookie: sessionCookie },
      body: JSON.stringify({ docId }),
    })).status,
    401,
  );

  // 3. Wrong token -> 401
  assert.equal(
    (await fetch(`${origin}/api/export-pdf`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': '0'.repeat(64) },
      body: JSON.stringify({ docId }),
    })).status,
    401,
  );

  // 4. Forged cookie with valid token -> 401
  assert.equal(
    (await fetch(`${origin}/api/export-pdf`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Origin: origin,
        'X-LexDocx-Token': TOKEN,
        Cookie: `lex_docx_session_${port}=${'a'.repeat(64)}`,
      },
      body: JSON.stringify({ docId }),
    })).status,
    401,
  );

  // 5. Authenticated POST /api/export-pdf -> 200
  const okRes = await fetch(`${origin}/api/export-pdf`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN, Cookie: sessionCookie },
    body: JSON.stringify({ docId }),
  });
  assert.equal(okRes.status, 200);
  const body = await okRes.json();
  assert.equal(body.ok, true);
  assert.equal(body.outputFileName, 'Umowa_główna.final.pdf');
  assert.equal(body.pageCount, 1);
  assert.match(body.downloadUrl, /^\/api\/documents\/.+\/export\/pdf\/download\?export=/);

  // Download without auth -> 401
  assert.equal((await fetch(origin + body.downloadUrl)).status, 401);

  // Download with browser session cookie -> 200, application/pdf, RFC 5987 Polish filename
  const dl = await fetch(origin + body.downloadUrl, { headers: { Cookie: sessionCookie } });
  assert.equal(dl.status, 200);
  assert.match(dl.headers.get('Content-Type') ?? '', /^application\/pdf\b/);
  const disp = dl.headers.get('Content-Disposition') ?? '';
  assert.ok(disp.includes(`filename*=UTF-8''${encodeURIComponent('Umowa_główna.final.pdf')}`), disp);
  const downloaded = Buffer.from(await dl.arrayBuffer());
  assert.equal(downloaded.subarray(0, 5).toString('ascii'), '%PDF-');
  assert.equal(sha256(downloaded), sha256(await fs.readFile(path.join(workspace, 'Umowa_główna.final.pdf'))));
});

test('R6c-S2 POST /api/export-pdf HTTP status codes: warnings (409) -> confirm (200) -> collision (409) -> overwrite (200) -> old link 410', async (t: TestContext) => {
  const arimr = await combinedWarningFixture();
  const { origin } = await startPdfServer(t, { 'arimr.docx': arimr });
  const docId = await openDoc(origin, 'arimr.docx');

  const postPdf = async (payload: unknown) => {
    const res = await fetch(`${origin}/api/export-pdf`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
      body: JSON.stringify(payload),
    });
    return { status: res.status, body: await res.json() };
  };

  // Missing docId -> 400
  const noDoc = await postPdf({});
  assert.equal(noDoc.status, 400);
  assert.equal(noDoc.body.code, 'invalid_request');
  assert.equal(noDoc.body.reason, 'Wskaż otwarty dokument (docId), dla którego ma zostać zapisany plik PDF.');

  // Unknown docId -> 404
  const unknownDoc = await postPdf({ docId: 'nie-istnieje' });
  assert.equal(unknownDoc.status, 404);
  assert.equal(unknownDoc.body.code, 'document_not_found');

  // Warnings without confirmation -> 409 with bound warningConfirmation token
  const warned = await postPdf({ docId });
  assert.equal(warned.status, 409);
  assert.equal(warned.body.code, 'export_warnings');
  assert.deepEqual(warned.body.overlapPages, [1, 3, 4, 5, 6]);
  assert.ok(warned.body.warningConfirmation?.fingerprint);

  // Legacy plain booleans without bound token are still refused (409)
  const legacyBooleans = await postPdf({ docId, acceptGlyphWarnings: true, acceptLayoutWarnings: true });
  assert.equal(legacyBooleans.status, 409);
  assert.equal(legacyBooleans.body.code, 'export_warnings');

  // Stale warningConfirmation token -> 409 stale_warning_confirmation
  const staleConfirm = await postPdf({
    docId,
    warningConfirmation: { ...warned.body.warningConfirmation, fingerprint: 'c'.repeat(64) },
  });
  assert.equal(staleConfirm.status, 409);
  assert.equal(staleConfirm.body.code, 'stale_warning_confirmation');
  assert.equal(
    staleConfirm.body.reason,
    'Ostrzeżenia eksportu PDF zmieniły się po potwierdzeniu. Sprawdź aktualne ostrzeżenia i potwierdź ponownie.',
  );

  // Confirm with exact bound warningConfirmation -> 200
  const first = await postPdf({ docId, warningConfirmation: warned.body.warningConfirmation });
  assert.equal(first.status, 200);
  assert.equal(first.body.ok, true);
  const firstUrl = first.body.downloadUrl as string;

  // Collision without overwrite -> 409
  const collision = await postPdf({ docId, warningConfirmation: warned.body.warningConfirmation });
  assert.equal(collision.status, 409);
  assert.equal(collision.body.code, 'output_exists');

  // Overwrite -> 200, old download link returns 410
  const second = await postPdf({ docId, warningConfirmation: warned.body.warningConfirmation, overwrite: true });
  assert.equal(second.status, 200);
  assert.equal(second.body.ok, true);

  const staleDl = await fetch(origin + firstUrl, { headers: { 'X-LexDocx-Token': TOKEN } });
  assert.equal(staleDl.status, 410);
  const freshDl = await fetch(origin + (second.body.downloadUrl as string), { headers: { 'X-LexDocx-Token': TOKEN } });
  assert.equal(freshDl.status, 200);
});

test('R6c-S3 Hub HTTP server stays responsive to /api/health while PDF export runs in worker thread', async (t: TestContext) => {
  const kprm = await readWordFixture('regulamin-pracy-kprm.docx');
  const { origin } = await startPdfServer(t, { 'regulamin.docx': kprm });
  const docId = await openDoc(origin, 'regulamin.docx');

  const pdfPromise = fetch(`${origin}/api/export-pdf`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId }),
  });

  await new Promise((r) => setTimeout(r, 80));
  const t0 = Date.now();
  const health = await fetch(`${origin}/api/health`);
  const elapsed = Date.now() - t0;
  assert.equal(health.status, 200);
  assert.ok(elapsed < 1000, `expected /api/health to stay responsive during PDF export, took ${elapsed} ms`);

  const res = await pdfPromise;
  assert.equal(res.status, 409);
  const body = await res.json();
  assert.equal(body.code, 'glyph_warnings');
  assert.ok(body.warningConfirmation?.fingerprint);

  // Confirm with bound token -> 200
  const confirmed = await fetch(`${origin}/api/export-pdf`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: origin, 'X-LexDocx-Token': TOKEN },
    body: JSON.stringify({ docId, warningConfirmation: body.warningConfirmation }),
  });
  assert.equal(confirmed.status, 200);
  const okBody = await confirmed.json();
  assert.equal(okBody.ok, true);
  assert.equal(okBody.pageCount, 32);
});
