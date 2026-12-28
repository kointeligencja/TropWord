import type { DocumentModel, ParagraphBlock } from './types';

/** Below this many words there is too little text to tell; the document is treated as Polish (the product's default). */
const MIN_WORDS = 40;
/** Polish contracts have about 25–40% of such words, bilingual ones above 10%, other languages (with Polish names) under 3%. */
const POLISH_SHARE = 0.05;
const POLISH_LETTER = /[ąćęłńśźż]/iu;
const POLISH_WORDS = new Set(('w z ze na nie od oraz lub albo jest przez przy dla jego jej ich umowy umowa umowie strony stron dni dnia '
  + 'niniejszej zwany zwana dalej tytułem kwota kwoty').split(' '));

/**
 * Whether the text is (also) Polish. Decides which audit checks and typography rules make sense; the interface language
 * has no influence. A bilingual contract counts as Polish. In doubt: Polish.
 */
export function isPolishText(texts: Iterable<string>): boolean {
  let words = 0;
  let polish = 0;
  for (const text of texts) {
    for (const [word] of text.matchAll(/\p{L}+/gu)) {
      words += 1;
      if (POLISH_WORDS.has(word.toLowerCase()) || POLISH_LETTER.test(word)) polish += 1;
    }
  }
  return words < MIN_WORDS || polish / words >= POLISH_SHARE;
}

export function isPolishDocument(model: DocumentModel): boolean {
  const text = (paragraph: ParagraphBlock) => paragraph.segments.map((segment) => ('text' in segment ? segment.text : '')).join('');
  return isPolishText(model.blocks.flatMap((block) => (block.kind === 'paragraph'
    ? [text(block)]
    : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs.map(text))))));
}
