/**
 * Folio reserves revision ids across batches; the host passes earlier ids back on reopen.
 * Validate the saved identities before trusting them. Reconciliation is still needed for structural
 * changes such as a paragraph join or an insertion shortened by accepting a nested deletion.
 */

export interface RevisionSignature {
  id: number;
  type: string;
  text: string;
  blockId: string | null;
  author: string;
  /** R2g: where the revision stands in the view the operation keeps (R or A); undefined when unknown. */
  offset?: number;
}

// R2h: folio gives a paragraph mark's revision the paragraph's text, which changes when the text's own revision is
// decided; the mark is the same revision, so its text is not part of the signature. With a known offset in the view
// the step keeps (a place in the whole body), the paragraph id is left out: joined paragraphs keep one of two ids.
const signature = (revision: RevisionSignature) =>
  `${revision.type}\0${/^paragraphMark/.test(revision.type) ? '' : revision.text}\0${revision.offset === undefined ? revision.blockId ?? '' : ''}\0${revision.author}\0${revision.offset ?? ''}`;

/** R5b-G: what a decision tells the renumbering: the w:ids it decides and whether the paragraphs stayed the same. */
export interface ShortenedInDecision {
  decided: ReadonlySet<number>;
  sameParagraphs: boolean;
}

/** R5b-G (G2): an insertion that kept its w:id and lost text (its record is updated with it). */
export interface Shortened {
  id: number;
  type: string;
  before: string;
  after: string;
}

/** Elements whose w:id is a revision id. */
const REVISION_TAG = /<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|tblPrExChange|cellIns|cellDel|cellMerge|numberingChange)\b[^>]*>/g;

/** The w:id values of revision elements in the XML. */
export function revisionTagIds(xml: string): Set<number> {
  const ids = new Set<number>();
  for (const tag of xml.match(REVISION_TAG) ?? []) {
    const id = /\sw:id\s*=\s*["'](\d+)["']/.exec(tag)?.[1];
    if (id) ids.add(Number(id));
  }
  return ids;
}

/**
 * New id for each revision after the operation: a revision matched to one before it keeps that one's id; a new one
 * keeps its id unless the session already used it, else gets the next unused one. Null when nothing changes.
 */
export function stableRevisionIds(
  before: readonly RevisionSignature[],
  after: readonly RevisionSignature[],
  used: ReadonlySet<number>,
  decision?: ShortenedInDecision,
  remapped?: Shortened[],
): Map<number, number> | null {
  // A proposal can add fresh ids and a decision can remove old ones. If both happen in one step,
  // an apparent addition could be a surviving revision under a new id. Reconcile those cases below.
  const previous = new Map(before.map((revision) => [revision.id, revision]));
  const seen = new Set<number>();
  let retained = 0;
  const stable = previous.size === before.length && after.every((revision) => {
    if (seen.has(revision.id)) return false;
    seen.add(revision.id);
    const old = previous.get(revision.id);
    if (!old) return !used.has(revision.id);
    retained += 1;
    return signature(old) === signature(revision);
  });
  if (stable && (retained === after.length || (!decision && retained === before.length))) return null;

  const map = new Map<number, number>();
  const taken = new Set<number>();
  const free = [...before];
  const claim = (revision: RevisionSignature, index: number) => {
    map.set(revision.id, free[index].id);
    taken.add(free[index].id);
    free.splice(index, 1);
  };
  const rest: RevisionSignature[] = [];
  for (const revision of after) {
    const index = free.findIndex((old) => old.id === revision.id && signature(old) === signature(revision));
    if (index >= 0) claim(revision, index);
    else rest.push(revision);
  }
  const shortened: RevisionSignature[] = [];
  for (const revision of rest) {
    const index = free.findIndex((old) => signature(old) === signature(revision));
    if (index >= 0) claim(revision, index);
    else shortened.push(revision);
  }
  // R5b-F (F2), R5b-G (G1): a revision that lost part of its text (a deletion nested in an insertion accepted: folio
  // takes the deleted text out of the insertion) is the same revision, only when that is unambiguous: in a decision
  // that joins or splits no paragraph, same kind, author and paragraph, its text what is left of the text of exactly one
  // such revision before (with nothing added), and that one not decided by this operation and not taken. Otherwise it
  // is a new revision (a decision then refuses, which is safe).
  const unmatched: RevisionSignature[] = [];
  for (const revision of shortened) {
    const candidates = !decision?.sameParagraphs || /^paragraphMark/.test(revision.type) ? [] : before
      .filter((old) => old.type === revision.type && old.author === revision.author && old.blockId === revision.blockId
        && revision.text.length < old.text.length && isSubsequence(revision.text, old.text));
    const only = candidates.length === 1 ? candidates[0] : undefined;
    const index = only && !decision!.decided.has(only.id) ? free.indexOf(only) : -1;
    if (index >= 0) {
      remapped?.push({ id: only!.id, type: revision.type, before: only!.text, after: revision.text });
      claim(revision, index);
    } else unmatched.push(revision);
  }
  let next = 0;
  for (const id of used) next = Math.max(next, id);
  for (const id of previous.keys()) next = Math.max(next, id);
  for (const { id } of after) next = Math.max(next, id);
  for (const revision of unmatched) {
    if (!used.has(revision.id) && !taken.has(revision.id) && !previous.has(revision.id)) {
      map.set(revision.id, revision.id);
      taken.add(revision.id);
    } else {
      next += 1;
      map.set(revision.id, next);
      taken.add(next);
    }
  }
  return [...map].every(([from, to]) => from === to) ? null : map;
}

/** Whether `part` is `whole` with some characters taken out (in order). */
function isSubsequence(part: string, whole: string): boolean {
  let at = 0;
  for (let i = 0; i < whole.length && at < part.length; i += 1) if (part[at] === whole[i]) at += 1;
  return at === part.length;
}

/** The XML with every revision element's w:id renamed by the map (one pass, so swaps are safe). */
export function renumberRevisions(xml: string, map: ReadonlyMap<number, number>): string {
  return xml.replace(REVISION_TAG, (tag) =>
    tag.replace(/(\sw:id\s*=\s*["'])(\d+)(["'])/, (whole, open: string, id: string, close: string) => {
      const to = map.get(Number(id));
      return to === undefined ? whole : `${open}${to}${close}`;
    }));
}
