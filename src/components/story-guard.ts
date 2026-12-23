/**
 * R3f item A (Sol's review of R3e), R3h item 1: the window edits the main body only. This is the last check on the save
 * path, for every route (a header or footer editor, an empty header/footer slot, a footnote or endnote editor, a
 * comment, and any route not known today): the stories the window may not edit must not change. A save is refused when
 * a header, footer, footnotes, endnotes or comments part (or its relationships) is added, removed or changed.
 *
 * R3h: the R3f allow-list ("only word/document.xml may change") refused legitimate body edits: a numbered or bullet
 * list changes word/numbering.xml and a heading may add a style to word/styles.xml. Those parts, and people, settings,
 * fontTable, content types and package metadata, may change. Browser-safe (JSZip only).
 *
 * R3n: the lawyer (the window's author) writes comments in the window. With the lawyer's name the comment parts are
 * judged by the comments themselves: the comments of the lawyer (and their entries in commentsExtended / commentsIds /
 * commentsExtensible) may be added, changed and removed; every comment of another author or of the assistant, and its
 * entries, must stay as it is. Headers, footers, footnotes and endnotes stay read-only. Without the name every comments
 * part is judged byte for byte, as before.
 *
 * R3o B5: the comments of others and of the assistant are protected by identity, not by (author, text) alone: each must
 * stay with its author, date, initials, text, anchor in the body (src/core/comment-protection.ts) and thread, and keep its
 * w14:paraId. Authors are compared exactly after trimming, case-sensitive (the hub's rule, isLawyerAuthor).
 *
 * PR 6: the packages are read through docx-package-cache.ts: each ArrayBuffer is unzipped and its parts decoded at most
 * once (the outgoing package of one save is the hub copy of the next). The checks themselves are unchanged.
 */
import { isLawyerAuthor, protectedCommentProblems } from '../core/comment-protection';
import { docxPackage, type CachedDocxPackage } from './docx-package-cache';
import { t } from '../i18n';

/** Parts of the stories that are read-only in the window (and their relationship parts). */
export const STORY_PART = /^word\/(?:_rels\/)?(?:header\d*|footer\d*|footnotes|endnotes|comments[A-Za-z]*)\.xml(?:\.rels)?$/;

const COMMENTS_PART = 'word/comments.xml';
/** Parts with one entry per comment, linked to the comment by w14:paraId or by the durable id. */
const COMMENT_LINK_PARTS = ['word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml'];
/** The comment parts judged by their content when the lawyer is known (their relationships may change with them). */
const isJudgedCommentPart = (name: string): boolean =>
  name === COMMENTS_PART || COMMENT_LINK_PARTS.includes(name) || /^word\/_rels\/comments[A-Za-z]*\.xml\.rels$/.test(name);

const xmlText = (value: string): string => value
  .replace(/&#x([0-9a-f]+);/gi, (_m, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
  .replace(/&#(\d+);/g, (_m, dec: string) => String.fromCodePoint(Number(dec)))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

/** Attributes of an element start by local name (the prefix is not the meaning). */
function attributesOf(start: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const match of start.matchAll(/(?:^|\s)(?:[\w.-]+:)?([\w.-]+)="([^"]*)"/g)) out[match[1]] = xmlText(match[2]);
  return out;
}

interface CommentFact {
  author: string;
  /** The text of the comment, paragraph by paragraph. */
  text: string;
  paraIds: string[];
}

/** The comments of a comments part, or null when the part cannot be read with certainty (the caller then compares bytes). */
function readComments(xml: string): CommentFact[] | null {
  const found: CommentFact[] = [];
  const full = /<((?:[\w.-]+:)?)comment((?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/\1comment>)/g;
  for (const match of xml.matchAll(full)) {
    const attributes = attributesOf(match[2] ?? '');
    const body = match[3] ?? '';
    const paragraphs = body.split(/<(?:[\w.-]+:)?p[\s>]/).slice(1);
    found.push({
      author: attributes.author ?? '',
      text: paragraphs.map((paragraph) => [...paragraph.matchAll(/<(?:[\w.-]+:)?(?:t|delText)(?:\s[^>]*)?>([^<]*)<\/(?:[\w.-]+:)?(?:t|delText)>/g)].map((part) => xmlText(part[1])).join('')).join('\n'),
      paraIds: [...body.matchAll(/\sparaId="([^"]*)"/g), ...body.matchAll(/\s[\w.-]+:paraId="([^"]*)"/g)].map((id) => id[1].toUpperCase()),
    });
  }
  // Every comment start must have been read (a prefix or a form this reader does not know is not guessed at).
  const starts = [...xml.matchAll(/<(?:[\w.-]+:)?comment[\s>/]/g)].length;
  return starts === found.length ? found : null;
}

/** Entries of a link part (one per comment) by their key, each as a canonical string of its attributes. */
function readEntries(xml: string, element: string, key: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const match of xml.matchAll(new RegExp(`<(?:[\\w.-]+:)?${element}((?:\\s[^>]*?)?)/?>`, 'g'))) {
    const attributes = attributesOf(match[1] ?? '');
    // The editor writes an entry for a comment that had none (only the paraId, done="0"): that says nothing, as no entry.
    if (element === 'commentEx' && attributes.done === '0') delete attributes.done;
    if (element === 'commentEx' && Object.keys(attributes).length === 1 && key in attributes) continue;
    const id = attributes[key];
    if (id !== undefined) out.set(id.toUpperCase(), JSON.stringify(Object.entries(attributes).sort(([a], [b]) => a.localeCompare(b))));
  }
  return out;
}

const sameBytes = (x: Uint8Array | undefined, y: Uint8Array | undefined): boolean =>
  x !== undefined && y !== undefined && x.length === y.length && x.every((byte, i) => byte === y[i]);

/** Not readable with certainty: the old rule, byte for byte, for the comments part and its link parts. */
async function bytesOfCommentParts(hubCopy: CachedDocxPackage, outgoing: CachedDocxPackage): Promise<string[]> {
  const changed: string[] = [];
  for (const name of [COMMENTS_PART, ...COMMENT_LINK_PARTS]) {
    const [x, y] = await Promise.all([hubCopy.partBytes(name), outgoing.partBytes(name)]);
    if ((x || y) && !sameBytes(x, y)) changed.push(name);
  }
  return changed;
}

/** The judged comment parts that differ (comments of others, or their entries, added, removed or changed). */
async function commentPartChanges(hubCopy: CachedDocxPackage, outgoing: CachedDocxPackage, lawyer: string): Promise<string[]> {
  const read = (pkg: CachedDocxPackage, name: string): Promise<Uint8Array | undefined> => pkg.partBytes(name);
  const [hubBytes, outBytes] = await Promise.all([read(hubCopy, COMMENTS_PART), read(outgoing, COMMENTS_PART)]);
  const changed: string[] = [];
  const [hubText, outText] = await Promise.all([hubCopy.partText(COMMENTS_PART), outgoing.partText(COMMENTS_PART)]);
  const hubComments = hubBytes ? readComments(hubText ?? '') : [];
  const outComments = outBytes ? readComments(outText ?? '') : [];
  if (hubComments === null || outComments === null) return bytesOfCommentParts(hubCopy, outgoing);
  // Author comparison as the hub's (editor-sync.ts): exactly after trimming, case-sensitive (isLawyerAuthor).
  const others = (comments: CommentFact[]) => comments.filter((comment) => !isLawyerAuthor(comment.author, lawyer));
  const protectedBefore = others(hubComments);
  const left = protectedBefore.map((comment) => JSON.stringify([comment.author, comment.text]));
  const right = others(outComments).map((comment) => JSON.stringify([comment.author, comment.text]));
  if (!sameMultiset(left, right)) changed.push(COMMENTS_PART);
  // R3o B5: by identity (paraId), date, initials, anchor and thread; null means the body could not be read with certainty.
  // Same as protectedCommentProblemsOfPackages, on the comment sources read once per package.
  const [sourcesBefore, sourcesAfter] = await Promise.all([hubCopy.commentSources(), outgoing.commentSources()]);
  const problems = protectedCommentProblems(sourcesBefore, sourcesAfter, lawyer);
  if (problems === null) return bytesOfCommentParts(hubCopy, outgoing);
  if (problems.length > 0 && !changed.includes(COMMENTS_PART)) changed.push(COMMENTS_PART);

  const protectedParaIds = new Set(protectedBefore.flatMap((comment) => comment.paraIds));
  const text = async (pkg: CachedDocxPackage, name: string): Promise<string> => (await pkg.partText(name)) ?? '';
  const [extendedBefore, extendedAfter, idsBefore, idsAfter, extensibleBefore, extensibleAfter] = await Promise.all([
    text(hubCopy, COMMENT_LINK_PARTS[0]), text(outgoing, COMMENT_LINK_PARTS[0]),
    text(hubCopy, COMMENT_LINK_PARTS[1]), text(outgoing, COMMENT_LINK_PARTS[1]),
    text(hubCopy, COMMENT_LINK_PARTS[2]), text(outgoing, COMMENT_LINK_PARTS[2]),
  ]);
  const keep = (name: string, before: Map<string, string>, after: Map<string, string>, keys: ReadonlySet<string>) => {
    for (const key of keys) if (before.get(key) !== after.get(key)) { changed.push(name); return; }
  };
  const extended = [readEntries(extendedBefore, 'commentEx', 'paraId'), readEntries(extendedAfter, 'commentEx', 'paraId')] as const;
  keep(COMMENT_LINK_PARTS[0], extended[0], extended[1], protectedParaIds);
  const ids = [readEntries(idsBefore, 'commentId', 'paraId'), readEntries(idsAfter, 'commentId', 'paraId')] as const;
  keep(COMMENT_LINK_PARTS[1], ids[0], ids[1], protectedParaIds);
  // commentsExtensible is keyed by the durable id; the protected ones are those of the protected comments.
  const protectedDurable = new Set([...protectedParaIds].flatMap((paraId) => {
    const durable = /"durableId","([^"]*)"/.exec(ids[0].get(paraId) ?? '')?.[1];
    return durable ? [durable.toUpperCase()] : [];
  }));
  keep(COMMENT_LINK_PARTS[2], readEntries(extensibleBefore, 'commentExtensible', 'durableId'), readEntries(extensibleAfter, 'commentExtensible', 'durableId'), protectedDurable);
  return changed;
}

function sameMultiset(left: readonly string[], right: readonly string[]): boolean {
  const counts = new Map<string, number>();
  for (const item of left) counts.set(item, (counts.get(item) ?? 0) + 1);
  for (const item of right) counts.set(item, (counts.get(item) ?? 0) - 1);
  return [...counts.values()].every((count) => count === 0);
}

/**
 * The read-only story parts that differ (added, removed or changed; sorted), or null when the packages cannot be read.
 * With `lawyer` the comment parts differ only when a comment of another author (or of the assistant) differs (R3n).
 */
export async function docxForeignPartChanges(outgoing: ArrayBuffer, hubCopy: ArrayBuffer, lawyer?: string): Promise<string[] | null> {
  let pa: CachedDocxPackage;
  let pb: CachedDocxPackage;
  try {
    [pa, pb] = await Promise.all([docxPackage(hubCopy), docxPackage(outgoing)]);
  } catch {
    return null;
  }
  const [a, b] = [pa.zip, pb.zip];
  const judged = (name: string) => lawyer !== undefined && isJudgedCommentPart(name);
  const names = new Set([...Object.keys(a.files), ...Object.keys(b.files)].filter((name) => STORY_PART.test(name) && !judged(name) && !(a.files[name]?.dir || b.files[name]?.dir)));
  const changed: string[] = [];
  for (const name of names) {
    const x = a.file(name);
    const y = b.file(name);
    if (!x || !y) {
      changed.push(name);
      continue;
    }
    const [bx, by] = await Promise.all([pa.partBytes(name), pb.partBytes(name)]);
    if (!sameBytes(bx, by)) changed.push(name);
  }
  if (lawyer !== undefined) {
    try {
      changed.push(...await commentPartChanges(pa, pb, lawyer));
    } catch {
      return null;
    }
  }
  return changed.sort();
}

/** The comment parts among `parts` (a refusal about them gets its own sentence). */
export const isCommentPartName = (name: string): boolean => /^word\/comments[A-Za-z]*\.xml$/.test(name);

export const FOREIGN_PART_MESSAGE = (parts: string[] | null) => {
  if (parts === null) {
    return t('Nie zapisano poprawek w Hubie: okno nie mogło sprawdzić, czy zapis nie zmienia nagłówków, stopek, przypisów ani komentarzy. Twoja treść została w oknie; następna poprawka spróbuje zapisu ponownie.');
  }
  const comments = parts.filter(isCommentPartName);
  const stories = parts.filter((name) => !isCommentPartName(name));
  const tail = t('Porównano pakiet, który okno miało wysłać, z kopią w Hubie. Twoja treść została w oknie; cofnij tę zmianę, a następna poprawka zapisze się normalnie.');
  if (comments.length > 0 && stories.length === 0) {
    return t`Nie zapisano poprawek w Hubie: zapis zmieniałby, przenosił albo usuwał komentarz innego autora lub Asystenta (jego treść, autora, datę, inicjały, miejsce w tekście, wątek albo identyfikator; ${comments.join(', ')}). W oknie możesz dodawać, zmieniać i usuwać tylko własne komentarze i odpowiedzi; cudze komentarze są tylko do odczytu, a cały wątek komentarzy Asystenta usuwa się w panelu TropWord. ${tail}`;
  }
  return t`Nie zapisano poprawek w Hubie: zapis zmieniałby nagłówki, stopki, przypisy lub komentarze (${parts.join(', ')}), a w tym oknie są one tylko do odczytu (własne komentarze prawnika są wyjątkiem). ${tail}`;
};
