import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';

// Word's negative vertical margins fix the body edge even when a header or footer needs more room.
// With positive margins Folio now moves the body out of the way.
export async function withFixedBodyEdge(bytes: Uint8Array, edge: 'top' | 'bottom', changeText: (xml: string) => string = (xml) => xml): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const part = 'word/document.xml';
  const xml = await zip.file(part)!.async('string');
  const fixed = xml.replace(new RegExp(`(<w:pgMar\\b[^>]*\\bw:${edge}=")(?=\\d)`), '$1-');
  assert.notEqual(fixed, xml, `expected a positive ${edge} margin`);
  zip.file(part, changeText(fixed));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function combinedWarningFixture(): Promise<Buffer> {
  const bytes = await readFile('tests/fixtures/word/formularz-ofertowy-arimr.docx');
  return withFixedBodyEdge(bytes, 'bottom', (xml) => {
    // The bundled math font covers ∑. Use an unsupported Georgian character to exercise confirmation.
    assert.ok(xml.includes('∑'));
    return xml.replace('∑', 'ა');
  });
}
