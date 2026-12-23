/**
 * R3n D3c (owner decision D3): when a conflict still happens, the window shows the lawyer's unsaved edits next to the
 * hub's new version and moves them over with one click. No automatic merge: an edit is moved only into a paragraph the
 * hub did not change (its text in the new version equals the text the lawyer started from); every other edit is shown
 * for the lawyer to retype. Paragraphs are named by w14:paraId; their text is the text after all tracked changes
 * (w:t, not w:delText). Browser-safe (JSZip and the core XML helpers only: no node: imports).
 */
import JSZip from 'jszip';
import { w14ParaIdOf, w14Prefixes } from '../core/para-ids';
import { indexXmlElements, type XmlElementSpan } from '../core/xml-spans';
import { unescapeXml } from '../core/xml-text';
import { msg, t } from '../i18n';

export interface ConflictEdit {
  paraId: string;
  /** Text the lawyer started from (null: a paragraph the lawyer added). */
  base: string | null;
  /** Text in the window (null: a paragraph the lawyer removed). */
  mine: string | null;
  /** Text in the hub's new version (null: not there). */
  hub: string | null;
  /** The hub did not change this paragraph: the edit can be moved onto the new version. */
  movable: boolean;
}

/** paraId → text after all tracked changes, for every body paragraph with a paraId; null when it cannot be read. */
export async function docxParagraphTexts(bytes: ArrayBuffer): Promise<Map<string, string> | null> {
  try {
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('word/document.xml')?.async('string');
    if (!xml) return null;
    const out = new Map<string, string>();
    const prefixes = w14Prefixes(xml); // the paraId is found by the w14 namespace, whatever its prefix and quotes
    const walk = (elements: readonly XmlElementSpan[]) => {
      for (const element of elements) {
        if (element.name === 'w:p') {
          const id = w14ParaIdOf(xml.slice(element.start, element.openEnd), prefixes);
          if (id) {
            let text = '';
            for (const match of xml.slice(element.start, element.end).matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)) text += unescapeXml(match[1]);
            out.set(id, text);
          }
        }
        walk(element.children);
      }
    };
    walk(indexXmlElements(xml));
    return out;
  } catch {
    return null;
  }
}

/**
 * The lawyer's paragraph edits (window vs the base), each with the hub's version of that paragraph. `changed`: paraIds
 * that differ in any way (dirty-paragraphs.ts); one whose text did not change (formatting only) is listed, not movable.
 */
export function conflictEdits(
  base: Map<string, string>, mine: Map<string, string>, hub: Map<string, string>, changed: readonly string[] = [],
  hubChanged: readonly string[] = [],
): ConflictEdit[] {
  // R3o S4: movable only into a paragraph the hub left exactly as it was: the same full signature (runs, formatting,
  // tracked changes: `hubChanged` from dirty-paragraphs.ts, hub vs base), the same text and the same place (the same
  // paragraph before it), so a reused paraId elsewhere never receives the edit.
  const previous = (paragraphs: Map<string, string>) => {
    const out = new Map<string, string>();
    let last = '';
    for (const id of paragraphs.keys()) {
      out.set(id, last);
      last = id;
    }
    return out;
  };
  const [basePrevious, hubPrevious] = [previous(base), previous(hub)];
  const untouched = (paraId: string, was: string) =>
    !hubChanged.includes(paraId) && hub.get(paraId) === was && basePrevious.get(paraId) === hubPrevious.get(paraId);
  const out: ConflictEdit[] = [];
  for (const [paraId, text] of mine) {
    const was = base.get(paraId);
    if (was === text) {
      if (changed.includes(paraId)) out.push({ paraId, base: was, mine: text, hub: hub.get(paraId) ?? null, movable: false });
      continue;
    }
    const now = hub.get(paraId) ?? null;
    out.push({ paraId, base: was ?? null, mine: text, hub: now, movable: was !== undefined && untouched(paraId, was) });
  }
  for (const [paraId, was] of base) {
    if (!mine.has(paraId)) out.push({ paraId, base: was, mine: null, hub: hub.get(paraId) ?? null, movable: false });
  }
  return out;
}

/** The one replacement that turns `a` into `b`: [from, to) of `a` replaced by `insert` (common prefix and suffix kept). */
export function textDiff(a: string, b: string): { from: number; to: number; insert: string } {
  let from = 0;
  while (from < a.length && from < b.length && a[from] === b[from]) from += 1;
  let suffix = 0;
  while (suffix < a.length - from && suffix < b.length - from && a[a.length - 1 - suffix] === b[b.length - 1 - suffix]) suffix += 1;
  return { from, to: a.length - suffix, insert: b.slice(from, b.length - suffix) };
}

export const CONFLICT_EDITS_TITLE = (count: number) =>
  t`Twoje niezapisane poprawki (${count}) obok nowej wersji z Hubu. Poprawki w akapitach, których nowa wersja nie zmieniła, można przenieść jednym kliknięciem; pozostałe przepisz ręcznie.`;

export const CONFLICT_LEFTOVER_MESSAGE =
  msg('Tych poprawek nie przeniesiono automatycznie (akapit zmienił się w nowej wersji, jest nowy albo usunięty, albo zmieniło się tylko formatowanie). Przepisz je ręcznie; tekst z okna jest poniżej.');
