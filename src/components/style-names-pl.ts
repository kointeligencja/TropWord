import { getLang } from '../i18n';

/**
 * Polish labels for Word's built-in paragraph styles, shown in the Folio formatting bar's style picker.
 * Display only: the stored style id (`Heading1`) never changes, and onValueChange still carries the id.
 */
const NAMES: ReadonlyArray<readonly [id: string, pl: string]> = [
  ['Normal', 'Normalny'],
  ['Title', 'Tytuł'],
  ['Subtitle', 'Podtytuł'],
  ['Quote', 'Cytat'],
  ['IntenseQuote', 'Cytat intensywny'],
  ['ListParagraph', 'Akapit z listą'],
  ['NoSpacing', 'Bez odstępów'],
  ['Caption', 'Legenda'],
  ['FootnoteText', 'Tekst przypisu'],
  ['EndnoteText', 'Tekst przypisu końcowego'],
  ['Header', 'Nagłówek strony'],
  ['Footer', 'Stopka'],
  ['BodyText', 'Tekst podstawowy'],
  ['TOCHeading', 'Nagłówek spisu treści'],
  ['Strong', 'Wyróżnienie mocne'],
  ['Emphasis', 'Wyróżnienie'],
  ...Array.from({ length: 9 }, (_, i): readonly [string, string] => [`Heading${i + 1}`, `Nagłówek ${i + 1}`]),
  ...Array.from({ length: 9 }, (_, i): readonly [string, string] => [`TOC${i + 1}`, `Spis treści ${i + 1}`]),
];

/** Key: style id or English style name with spaces removed, lower-cased ("Heading 1", "heading 1", "Heading1"). */
const key = (s: string): string => s.replace(/\s+/g, '').toLowerCase();

const BY_KEY = new Map<string, string>(NAMES.map(([id, pl]) => [key(id), pl]));
// Word's English names that differ from the ids.
for (const [name, id] of [['toc 1', 'TOC1'], ['List Paragraph', 'ListParagraph'], ['No Spacing', 'NoSpacing'], ['Intense Quote', 'IntenseQuote'], ['footnote text', 'FootnoteText'], ['endnote text', 'EndnoteText'], ['Body Text', 'BodyText'], ['TOC Heading', 'TOCHeading']] as const) {
  const pl = BY_KEY.get(key(id));
  if (pl) BY_KEY.set(key(name), pl);
}
for (let i = 2; i <= 9; i += 1) BY_KEY.set(key(`toc ${i}`), `Spis treści ${i}`);

/** Word's own English names, from the ids: `Heading1` → "Heading 1", `BodyText` → "Body Text". */
const englishName = (id: string): string => id.replace(/^TOC(?=.)/, 'TOC ').replace(/([a-z])(?=[A-Z0-9])/g, '$1 ');
const ENGLISH_BY_POLISH = new Map(NAMES.map(([id, pl]) => [pl, englishName(id)]));

/** Label (in the interface language) for a known English style id/name, or undefined (unknown/custom/Polish names stay as they are). */
export function styleLabel(idOrName: string): string | undefined {
  const polish = BY_KEY.get(key(idOrName));
  return polish && getLang() === 'en' ? ENGLISH_BY_POLISH.get(polish) : polish;
}

/** id → label for the select `items` prop (so the closed picker shows the label for a selected id). */
export const POLISH_STYLE_ITEMS: Readonly<Record<string, string>> = Object.fromEntries(NAMES);
const ENGLISH_STYLE_ITEMS: Readonly<Record<string, string>> = Object.fromEntries(NAMES.map(([id]) => [id, englishName(id)]));
export const styleItems = () => (getLang() === 'en' ? ENGLISH_STYLE_ITEMS : POLISH_STYLE_ITEMS);
