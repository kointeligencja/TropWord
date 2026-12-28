/**
 * Interface language (Polish / English).
 *
 * - The Polish text in the source code is the key; `en.ts` maps it to English. With Polish selected (and in Node: Hub, MCP,
 *   unit tests) every function returns its input unchanged, so nothing outside the window can change because of a language.
 * - `t('…')` and t`… ${x} …` translate texts written in the window code.
 * - `tm(message)` translates a finished Polish message received from the Hub, at the moment it is displayed. The Hub, saved
 *   files, the Trop contract and MCP answers stay Polish.
 * - A text with no translation is shown in Polish, never hidden.
 */
import { useSyncExternalStore } from 'react';
import { polishCount } from '../core/polish';
import { EN } from './en';
import { EN_HUB } from './en-hub';

export type Lang = 'pl' | 'en';
export const LANG_STORAGE_KEY = 'tropword:lang';

let current: Lang = 'pl';
const listeners = new Set<() => void>();

/** Saved choice first; otherwise Polish for a Polish browser and English for any other. */
export function detectLang(saved: string | null, browserLanguages: readonly string[]): Lang {
  if (saved === 'pl' || saved === 'en') return saved;
  const first = browserLanguages[0];
  return !first || /^pl\b/i.test(first) ? 'pl' : 'en';
}

export const getLang = (): Lang => current;

function apply(lang: Lang) {
  current = lang;
  if (typeof document !== 'undefined') {
    document.documentElement.lang = lang;
    document.title = t('TropWord — Lokalny edytor DOCX dla prawników');
  }
  for (const listener of [...listeners]) listener();
}

function readSaved(): string | null {
  try {
    return window.localStorage.getItem(LANG_STORAGE_KEY);
  } catch {
    return null;
  }
}

/** Called once before the first render; also follows a change made in another TropWord tab. */
export function initLang() {
  apply(detectLang(readSaved(), navigator.languages?.length ? navigator.languages : [navigator.language]));
  window.addEventListener('storage', (event) => {
    if (event.key !== LANG_STORAGE_KEY) return;
    const next = detectLang(event.newValue, navigator.languages);
    if (next !== current) apply(next);
  });
}

export function setLang(lang: Lang) {
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(LANG_STORAGE_KEY, lang);
    } catch {
      // Private mode: the choice lasts until the tab is closed.
    }
  }
  if (lang !== current) apply(lang);
}

function subscribe(listener: () => void) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

/** Re-renders the component when the language changes. Needed in App and in every `memo` component. */
export const useLang = (): Lang => useSyncExternalStore(subscribe, getLang, getLang);

/**
 * `{0}` inserts a value; `{0|change|changes}` picks the singular or plural form for it; `{0#}` inserts only its leading
 * number (Hub messages contain ready Polish counts such as "3 zmiany").
 */
export function fill(pattern: string, values: readonly unknown[]): string {
  return pattern.replace(/\{(\d+)(#)?(?:\|([^|{}]*)\|([^|{}]*))?\}/g, (_, index: string, hash?: string, one?: string, many?: string) => {
    const value = values[Number(index)];
    if (hash) return String(Number.parseInt(String(value), 10));
    if (one === undefined) return String(value);
    return Number.parseInt(String(value), 10) === 1 ? one : (many ?? '');
  });
}

export const templateKey = (parts: readonly string[]): string =>
  parts.reduce((key, part, index) => (index === 0 ? part : `${key}{${index - 1}}${part}`), '');

export function t(text: string | TemplateStringsArray, ...values: unknown[]): string {
  if (typeof text === 'string') return current === 'pl' ? text : (EN[text] ?? text);
  const key = templateKey(text);
  return fill(current === 'pl' ? key : (EN[key] ?? key), values);
}

/** "3 zmiany" / "3 changes": the Polish forms are the keys, English uses the first and the last one. */
export function countText(count: number, one: string, few: string, many: string): string {
  return current === 'pl' ? polishCount(count, one, few, many) : `${count} ${t(count === 1 ? one : many)}`;
}

/** Display name of an author: only the built-in Assistant has a translated name. */
export const authorLabel = (author: string): string => (author === 'Asystent' ? t('Asystent') : author);

/** Marks a Polish text kept in a constant; translate it with `t(constant)` where it is displayed. */
export const msg = (text: string): string => text;

interface HubPattern {
  regex: RegExp;
  english: string;
  quoted: boolean[];
  /** Length of the fixed text: the most specific pattern wins. */
  weight: number;
}
let hubPatterns: HubPattern[] | null = null;
const hubCache = new Map<string, string>();

function patterns(): HubPattern[] {
  hubPatterns ??= Object.entries({ ...EN, ...EN_HUB })
    .filter(([key]) => /\{\d+\}/.test(key))
    .map(([key, english]) => {
      const fixed = key.split(/\{\d+\}/);
      return {
        regex: new RegExp(`^${fixed.map((part) => part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('([\\s\\S]*?)')}$`),
        english,
        quoted: fixed.slice(0, -1).map((part) => /[„"]$/.test(part)),
        weight: fixed.join('').trim().length,
      };
    })
    .filter((pattern) => pattern.weight >= 4)
    .sort((a, b) => b.weight - a.weight);
  return hubPatterns;
}

/** "3 zmiany" or "2 zmiany i 1 komentarz": counts with a ready Polish word form. */
function translateCounts(text: string): string | null {
  const parts = text.split(' i ').map((part) => {
    const match = /^(\d+) (\p{L}[\p{L} ]*)$/u.exec(part);
    const word = match && (EN_HUB[match[2]!] ?? EN[match[2]!]);
    return match && word ? `${match[1]} ${word}` : null;
  });
  return parts.every((part) => part !== null) ? parts.join(' and ') : null;
}

/** "3 zmiany autora: Jan Kowalski; 1 zmianę (bez zapisanego autora)": changes per author. The names stay as they are. */
function translateChangesByAuthor(text: string): string | null {
  const parts = text.split('; ').map((part) => {
    const match = /^(\d+ (?:otwart\p{L}+ )?zmian\p{L}*) (?:autora: (.+)|\((bez zapisanego autora)\))$/su.exec(part);
    const count = match && translateCounts(match[1]!);
    if (!count) return null;
    return match![3] ? `${count} (${EN_HUB[match![3]!] ?? match![3]})` : fill(EN_HUB['{0} autora: {1}'] ?? '', [count, match![2]]);
  });
  return parts.every((part) => part !== null) ? parts.join('; ') : null;
}

function translateHubText(text: string, depth: number): string {
  const exact = EN_HUB[text] ?? EN[text];
  if (exact !== undefined) return exact;
  const counts = translateCounts(text);
  if (counts) return counts;
  const byAuthor = translateChangesByAuthor(text);
  if (byAuthor) return byAuthor;
  if (depth > 4 || !/\p{L}{2}/u.test(text)) return text;
  for (const { regex, english, quoted } of patterns()) {
    const match = regex.exec(text);
    // Values in quotes are names, file names or document text: never translated.
    if (match) return fill(english, match.slice(1).map((value, index) => (quoted[index] ? value : translateHubText(value ?? '', depth + 1))));
  }
  // Several sentences glued together by the Hub: translate them one by one.
  const sentences = text.split(/(?<=[.!?…])\s+(?=\p{Lu}|„)/u);
  if (sentences.length > 1) return sentences.map((part) => translateHubText(part, depth + 1)).join(' ');
  // An untranslated value (usually a list of names): only the quotation marks and the total around them.
  return text
    .replace(/„([^”]*)”/g, '“$1”')
    .replace(/(^|, )bez zapisanego autora(?=, |$)/g, (_, before: string) => `${before}${EN_HUB['bez zapisanego autora']}`)
    .replace(/ \(łącznie (\d+)\)/g, (_, total: string) => fill(EN_HUB[' (łącznie {0})'] ?? '', [total]));
}

/** Translates a message that came from the Hub. Never pass contract text, names or file contents. */
export function tm(text: string): string;
export function tm(text: string | null | undefined): string | null | undefined;
export function tm(text: string | null | undefined): string | null | undefined {
  if (!text || current === 'pl') return text;
  let result = hubCache.get(text);
  if (result === undefined) {
    result = translateHubText(text, 0);
    if (hubCache.size > 500) hubCache.clear();
    hubCache.set(text, result);
  }
  return result;
}
