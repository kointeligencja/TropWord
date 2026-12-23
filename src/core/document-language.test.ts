import assert from 'node:assert/strict';
import { test } from 'node:test';
import { isPolishDocument, isPolishText } from './document-language';
import { runLegalAudit } from './legal-audit';
import type { DocumentModel } from './types';

const ENGLISH = [
  'Website Development Agreement',
  'made on [date] between Larch Coffee Roasters Ltd (the “Client”) and Swallow Studio Ltd (the "Contractor").',
  'The Contractor will design and launch the Client’s online store no later than 31 March 2027, as set out in Schedule 1.',
  'The fee is £48,000 plus VAT. The Client shall pay it in full within 14 - 30 days of receiving the  Contractor’s invoice.',
  'For each day of delay, the Contractor shall pay liquidated damages. The Supplier may terminate under clause 7.',
];
const POLISH = [
  'Umowa o wykonanie strony internetowej zawarta dnia 4 stycznia 2027 r. pomiędzy spółką Modrzew a Wykonawcą.',
  'Wykonawca zaprojektuje i uruchomi sklep internetowy Zamawiającego nie później niż do 31 marca 2027 r.',
  'Zamawiający zapłaci wynagrodzenie w terminie 14 dni od doręczenia faktury przez Wykonawcę na adres "biuro".',
];
const model = (texts: string[]): DocumentModel => ({
  docId: 'd', fileName: 'x.docx', docRevision: 1, mode: 'draft', comments: [],
  blocks: texts.map((text, i) => ({
    kind: 'paragraph', anchorId: `p_${i + 1}`, locationLabel: `p_${i + 1}`, style: 'Normal',
    segments: [{ type: 'text', id: `s${i}`, text }],
  })),
}) as unknown as DocumentModel;

test('Polish, bilingual and very short texts count as Polish; English and German do not', () => {
  assert.equal(isPolishText(POLISH), true);
  assert.equal(isPolishText([...POLISH, ...ENGLISH]), true);
  assert.equal(isPolishText(['Agreement', 'made on 4 January']), true);
  assert.equal(isPolishText(ENGLISH), false);
  assert.equal(isPolishText([...ENGLISH, 'Signed in Kraków by Łukasz Żak.']), false);
  assert.equal(isPolishText(['Der Auftragnehmer entwickelt den Online-Shop des Auftraggebers bis zum 31. März 2027. Die Vergütung beträgt 48.000 Euro zuzüglich Umsatzsteuer und ist innerhalb von 14 Tagen nach Erhalt der Rechnung in voller Höhe zu zahlen. Änderungen dieses Vertrages bedürfen der Schriftform, was auch für diese Klausel gilt.']), false);
  assert.equal(isPolishDocument(model(ENGLISH)), false);
});

test('an English contract gets only the general checks, and the report says so', () => {
  const report = runLegalAudit(model(ENGLISH), undefined, { includeOrphanSpaces: true });
  assert.equal(report.documentLanguage, 'other');
  assert.deepEqual(report.checksRun, ['pre_send']);
  assert.deepEqual([...new Set(report.findings.map((finding) => finding.ruleId))].sort(), ['placeholder', 'typography_double_space']);
});

test('a Polish contract is audited as before', () => {
  const report = runLegalAudit(model(POLISH));
  assert.equal('documentLanguage' in report, false);
  assert.equal(report.checksRun.length, 4);
  assert.ok(report.findings.some((finding) => finding.ruleId === 'typography_quotes'));
});
