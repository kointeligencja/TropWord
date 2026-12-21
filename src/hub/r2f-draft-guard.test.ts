/**
 * R2f (item 2): in draft mode a foreign comment's markers must move exactly as far as the edit moved the text. A
 * serializer that leaves them at their old offsets (so the comment covers different text) is refused.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, inspect, openCase } from '../../tests/acceptance/helpers';
import { a1WithForeignComment } from '../../tests/acceptance/commented-a1';
import { indexXmlElements, type XmlElementSpan } from '../core/xml-spans';
import type { EngineSession } from '../core/engine-session';

const foreign = 'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Recenzent Testowy) w miejscu p_002.';

test('R2f folio (item 2): draft mode, markers left at their old offsets after an edit before the comment are refused', async (t) => {
  const c = await openCase('folio', 'a1-lo', undefined, await a1WithForeignComment());
  t.after(c.cleanup);
  await c.hub.setWorkMode(c.docId, 'draft');
  const session = (c.hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(c.docId)!;
  const serialize = session.serialize.bind(session);
  let mutated = false;
  session.serialize = async () => {
    const zip = await JSZip.loadAsync(await serialize());
    const xml = await zip.file('word/document.xml')!.async('string');
    // Correct after "Żetony" → "ŻetonyX": the comment covers "czekają w" (offsets 8–17). The mutant keeps 7–16.
    const nodes = (spans: XmlElementSpan[]): XmlElementSpan[] => spans.flatMap((el) => [el, ...nodes(el.children)]);
    const paragraph = nodes(indexXmlElements(xml)).find((p) => p.name === 'w:p' && xml.slice(p.start, p.end).includes('czekają w'));
    assert.ok(paragraph);
    const start = paragraph.children.findIndex((e) => e.name === 'w:commentRangeStart');
    const [space, marker, run, end, reference] = paragraph.children.slice(start - 1, start + 4);
    const raw = (el: XmlElementSpan) => xml.slice(el.start, el.end);
    assert.deepEqual([space.name, marker.name, run.name, end.name, reference.name], ['w:r', 'w:commentRangeStart', 'w:r', 'w:commentRangeEnd', 'w:r']);
    assert.match(raw(space), /> <\/w:t>/);
    assert.match(raw(reference), /<w:commentReference\b/);
    const next = xml.slice(0, space.start) + raw(marker) + raw(space)
      + '<w:r><w:t xml:space="preserve">czekają </w:t></w:r>' + raw(end) + raw(reference)
      + '<w:r><w:t>w</w:t></w:r>' + xml.slice(reference.end);
    mutated ||= next !== xml;
    zip.file('word/document.xml', next);
    return zip.generateAsync({ type: 'uint8array' });
  };
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'Żetony', occurrence: 1, newText: 'ŻetonyX', reason: 'Test.' });
  session.serialize = serialize;
  assert.ok(mutated, 'the mutant left the markers at their old offsets');
  assert.equal(answer.reason, foreign);
});

test('R2f folio (item 2): draft mode, the same edit without the mutant is applied and the comment still covers "czekają w"', async (t) => {
  const c = await openCase('folio', 'a1-lo', undefined, await a1WithForeignComment());
  t.after(c.cleanup);
  await c.hub.setWorkMode(c.docId, 'draft');
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'Żetony', occurrence: 1, newText: 'ŻetonyX', reason: 'Test.' });
  assert.equal(answer.status, 'applied', answer.reason);
  assert.equal((await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText, 'ŻetonyX czekają w kasetce.');
});
