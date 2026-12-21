import { w14ParaIdOf, w14Prefixes } from './para-ids';
import { documentParagraphPlaces, type ForeignChangeKey } from './ooxml-structure';
import { isAuthorlessProtectedElement, readRevisionAuthorship } from './revision-authors';
import { unescapeXml, xmlAttribute } from './xml-text';
import { canonicalizeElement, parseXml, type XmlElement } from './canon-xml';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { isFolioNamespace } from './folio-markup';
import { readZipPackage } from './zip-cache';

const foreignPart = /^word\/.+\.xml$/i;
const commentMarker = /^w:comment(?:RangeStart|RangeEnd|Reference)$/;

export interface ForeignElement {
  part: string;
  outerXml: string;
  author: string;
  unrecordedAuthor?: boolean;
  conflictingAuthors?: boolean;
  name: string;
  revisionId?: string;
  kind: 'authored' | 'comment-marker';
  place: string;
  /** R7a-B3: the namespace bindings in scope at the element (root and ancestors, default namespace included), as declarations; a fragment is read with them. */
  namespaces?: string;
  /**
   * R2d: where a marker of a foreign comment stands: the w14:paraId of its paragraph (when it has one) and the
   * characters before it in that paragraph (text, tabs, breaks), each with the nearest insertion and deletion around
   * it (own = not foreign; key = the revision, so a change this action resolves is known).
   */
  markerPosition?: { paraId?: string; before: RangeNode[]; after?: RangeNode[]; stream?: RangeStream; markChange?: RangeRevision; prevMarkChange?: RangeRevision };
  /** Foreign ancestors, outermost first. An ancestor does not exempt this element. */
  coveredBy: Array<{ part: string; name: string; revisionId: string; author: string }>;
}

interface RangeRevision {
  own: boolean;
  key: { part: string; name: string; revisionId?: string; author: string };
}

/** R2e: the operation's own text edit, in the visible text of its anchor (as inspect_document shows it). */
export interface OperationEdit {
  anchorId: string;
  /** D18: post-operation anchor of `anchorId` when an earlier insert in the same batch shifted positional numbering. */
  afterAnchorId?: string;
  start: number;
  end: number;
  /** New length minus old length, in visible characters (tabs and breaks are not part of the visible text). */
  delta: number;
  /** R2f (item 3): tabs and breaks the new text adds (they are counted apart from the visible characters). */
  oneCharDelta?: number;
  /** R5b-E (E2): the operation added the untracked paragraph `anchorId` (draft mode); it is that anchor after the operation. */
  newParagraph?: boolean;
  /**
   * R5b-F (F3): typography of the whole document without tracking (draft mode): plain characters may be replaced one
   * for one in any paragraph (a span of the same length), nothing else; `anchorId` is empty and no paragraph is edited.
   * Every marker keeps its offset and its place among the characters, so the comment covers the same span.
   */
  substitutions?: boolean;
  /** D18: multiple untracked edits/inserts applied in a single draft-mode propose_batch call. */
  batch?: readonly OperationEdit[];
}

/** R5b-F (F3): the edit of a typography pass without tracking (same-length replacements of plain characters). */
export const TYPOGRAPHY_SUBSTITUTIONS: OperationEdit = { anchorId: '', start: 0, end: 0, delta: 0, substitutions: true };

interface RangeNode {
  length: number;
  /** R5b-C: the characters (a tab, break and the like is one control character). */
  text: string;
  /** A tab, break or similar: one character that inspect_document does not show. */
  oneChar?: boolean;
  ins?: RangeRevision;
  del?: RangeRevision;
}

/**
 * A marker's character offset in its paragraph, read without the insertions that are own or resolved by this
 * action (`before`: a new proposal, a rejection) or without such deletions (`after`: an acceptance). The operation's
 * own edits in the paragraph therefore do not move the marker; anything else that moves it does.
 */
function markerOffset(nodes: readonly RangeNode[], resolved: readonly ForeignChangeKey[], view: 'before' | 'after'): number | string {
  const settled = (revision?: RangeRevision) =>
    Boolean(revision && (revision.own || resolved.some((key) => keyMatches(revision.key, key))));
  return nodes.filter((node) => !settled(view === 'before' ? node.ins : node.del)).reduce((sum, node) => sum + node.length, 0);
}

export class ForeignInvariantError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ForeignInvariantError';
  }
}

function foreignAuthorship(openTag: string, elementName: string, ownAuthors: ReadonlySet<string>) {
  const { author, conflicting } = readRevisionAuthorship(openTag);
  if (conflicting) return { author: 'Nieznany', conflictingAuthors: true };
  if (isAuthorlessProtectedElement(elementName) && !author?.trim()) {
    return { author: 'Nieznany', unrecordedAuthor: true };
  }
  if (author !== undefined && !ownAuthors.has(author)) return { author };
  return undefined;
}

function partPlace(part: string): string {
  const header = part.match(/^word\/header(\d*)\.xml$/i);
  if (header) return header[1] ? `Nagłówek ${header[1]}` : 'nagłówek';
  const footer = part.match(/^word\/footer(\d*)\.xml$/i);
  if (footer) return footer[1] ? `Stopka ${footer[1]}` : 'stopka';
  if (/footnotes\.xml$/i.test(part)) return 'przypis';
  if (/endnotes\.xml$/i.test(part)) return 'przypis końcowy';
  if (/comments/i.test(part)) return 'komentarz';
  if (/people\.xml$/i.test(part)) return 'wykaz osób';
  return 'treść główna';
}

function placeAt(part: string, offset: number, places: ReadonlyArray<{ start: number; end: number; anchorId: string }>): string {
  if (part !== 'word/document.xml') return partPlace(part);
  let anchor = '';
  for (const place of places) {
    if (offset >= place.start && offset < place.end) anchor = place.anchorId;
  }
  return anchor || 'treść główna';
}

const foreignPartHint = /author|<w:(?:ins|del|moveFrom|moveTo|tblGridChange|cellIns|cellDel|cellMerge|numberingChange|customXml(?:Ins|Del|MoveFrom|MoveTo)RangeStart|move(?:From|To)RangeStart|comment|\w+Pr(?:Ex)?Change)[\s/>]/;
const commentMarkerHint = /comment(?:RangeStart|RangeEnd|Reference)/;

/**
 * Every element with a foreign author, plus the range markers of a foreign comment.
 * The outer XML includes all descendants.
 */
export function collectForeignElements(
  parts: ReadonlyMap<string, string>,
  ownAuthors: ReadonlySet<string>,
): ForeignElement[] {
  const found: ForeignElement[] = [];
  const commentAuthors = new Map<string, string>();
  for (const [part, xml] of parts) {
    if (!foreignPart.test(part)) continue;
    if (!foreignPartHint.test(xml)) continue;
    const places = part === 'word/document.xml' ? documentParagraphPlaces(xml) : [];
    const visit = (element: XmlElementSpan, coveredBy: ForeignElement['coveredBy'], scope: NamespaceScope): void => {
      const open = xml.slice(element.start, element.openEnd);
      const authorship = foreignAuthorship(open, element.name, ownAuthors);
      let next = coveredBy;
      if (authorship) {
        const { author } = authorship;
        const revisionId = xmlAttribute(open, 'w:id');
        const recorded: ForeignElement = {
          part,
          outerXml: xml.slice(element.start, element.end),
          ...authorship,
          name: element.name,
          revisionId,
          kind: 'authored',
          place: placeAt(part, element.start, places),
          namespaces: serializeScope(scope),
          coveredBy,
        };
        found.push(recorded);
        if (element.name === 'w:comment' && revisionId) commentAuthors.set(revisionId, author);
        if (revisionId) next = [...coveredBy, { part, name: element.name, revisionId, author }];
      }
      const inner = withDeclarationsOf(scope, open);
      element.children.forEach((child) => visit(child, next, inner));
    };
    indexXmlElements(xml).forEach((element) => visit(element, [], new Map()));
  }

  if (commentAuthors.size === 0) return found;
  for (const [part, xml] of parts) {
    if (!foreignPart.test(part)) continue;
    if (!commentMarkerHint.test(xml)) continue;
    const places = part === 'word/document.xml' ? documentParagraphPlaces(xml) : [];
    // Characters of the paragraph being read (stack: a text box paragraph sits inside another paragraph).
    const paragraphs: Array<{
      paraId?: string;
      nodes: RangeNode[];
      markers: Array<{ position: NonNullable<ForeignElement['markerPosition']>; at: number }>;
      /** R5b-D: this paragraph's tokens of the part's stream, and its mark's own change (w:pPr/w:rPr/w:ins|w:del). */
      index: number;
      tokens: StreamToken[];
      markIns?: RangeRevision;
      markDel?: RangeRevision;
    }> = [];
    const oneCharacter = /^w:(?:tab|br|cr|noBreakHyphen|softHyphen|sym)$/;
    // R5b-D: the part read as one stream of characters, paragraph marks and foreign comment markers (see RangeStream).
    const stream: RangeStream = { part, tokens: [], paragraphs: [], ownInsertionIds: new Set(), revisions: new Set() };
    const ownInsertionIds = stream.ownInsertionIds as Set<string>;
    const revisions = stream.revisions as Set<string>;
    const partMarkers: Array<NonNullable<ForeignElement['markerPosition']>> = [];
    let previousMarkOwn = false;
    const openRanges = new Set<string>();
    // The container of the paragraphs being read: the body, a table cell, a text box, a note, a comment, a header.
    let nextContainerId = 1;
    const containers: Array<{ kind: string; id: number; lastMark?: RangeRevision }> = [{ kind: partPlace(part), id: 0 }];
    const containerOf = (name: string): string | undefined =>
      name === 'w:tc' ? 'cell' : name === 'w:txbxContent' ? 'textbox' : name === 'w:footnote' || name === 'w:endnote' ? 'note'
      : name === 'w:comment' ? 'comment' : undefined;
    const revisionOf = (span: XmlElementSpan): RangeRevision => {
      const tag = xml.slice(span.start, span.openEnd);
      const authorship = foreignAuthorship(tag, span.name, ownAuthors);
      return { own: !authorship, key: { part, name: span.name, revisionId: xmlAttribute(tag, 'w:id'), author: authorship?.author ?? '' } };
    };
    const emit = (token: StreamToken) => {
      const paragraph = paragraphs[paragraphs.length - 1];
      (paragraph ? paragraph.tokens : stream.tokens).push(token);
    };
    const visit = (
      element: XmlElementSpan,
      coveredBy: ForeignElement['coveredBy'],
      parent: string,
      ins: RangeRevision | undefined,
      del: RangeRevision | undefined,
      scope: NamespaceScope,
    ): void => {
      const open = xml.slice(element.start, element.openEnd);
      const authorship = foreignAuthorship(open, element.name, ownAuthors);
      let next = coveredBy;
      if (authorship) {
        const { author } = authorship;
        const revisionId = xmlAttribute(open, 'w:id');
        if (revisionId) next = [...coveredBy, { part, name: element.name, revisionId, author }];
      }
      if (element.name === 'w:ins' || element.name === 'w:del') {
        const revision: RangeRevision = {
          own: !authorship,
          key: { part, name: element.name, revisionId: xmlAttribute(open, 'w:id'), author: authorship?.author ?? '' },
        };
        if (element.name === 'w:ins') ins = revision;
        else del = revision;
        if (element.name === 'w:ins' && revision.own && revision.key.revisionId) ownInsertionIds.add(revision.key.revisionId);
        if (revision.key.revisionId) revisions.add(`${element.name}:${revision.key.revisionId}`);
      }
      const paragraph = paragraphs[paragraphs.length - 1];
      if (paragraph && element.name === 'w:pPr') {
        // The paragraph mark's own insertion or deletion (a paragraph proposed or removed as a tracked change).
        for (const change of element.children.find((child) => child.name === 'w:rPr')?.children ?? []) {
          if (change.name === 'w:ins') paragraph.markIns = revisionOf(change);
          else if (change.name === 'w:del') paragraph.markDel = revisionOf(change);
        }
      }
      if (paragraph && (element.name === 'w:t' || element.name === 'w:delText')) {
        const text = unescapeXml(xml.slice(element.openEnd, element.end).replace(/<[^>]*>/g, ''));
        paragraph.nodes.push({ length: text.length, text, ins, del });
        if (text) paragraph.tokens.push({ kind: 'text', text, paragraph: paragraph.index, ins, del });
      } else if (paragraph && parent === 'w:r' && oneCharacter.test(element.name)) {
        paragraph.nodes.push({ length: 1, text: '\u0001', ins, del, oneChar: true });
        paragraph.tokens.push({ kind: 'text', text: '\u0001', paragraph: paragraph.index, ins, del });
      }
      if (commentMarker.test(element.name)) {
        const commentId = xmlAttribute(open, 'w:id');
        const markerAuthor = commentId ? commentAuthors.get(commentId) : undefined;
        if (markerAuthor && commentId) {
          // A marker inside a paragraph and one between paragraphs (a child of the body or a cell) are different places.
          emit({ kind: 'marker', text: `${element.name}:${commentId}:${paragraph ? 'inline' : 'block'}`, paragraph: paragraph?.index ?? -1, commentId });
          if (paragraph) stream.paragraphs[paragraph.index].comments.add(commentId);
          // R5b-E (E4): a paragraph between the start and the end of a range is covered too.
          if (element.name === 'w:commentRangeStart') openRanges.add(commentId);
          else if (element.name === 'w:commentRangeEnd') openRanges.delete(commentId);
          const position: NonNullable<ForeignElement['markerPosition']> = { paraId: paragraph?.paraId, before: [...(paragraph?.nodes ?? [])], stream };
          partMarkers.push(position);
          // R5b-B1: the characters after the marker are known when its paragraph ends.
          paragraph?.markers.push({ position, at: paragraph.nodes.length });
          found.push({
            part,
            outerXml: xml.slice(element.start, element.end),
            author: markerAuthor,
            name: element.name,
            kind: 'comment-marker',
            place: placeAt(part, element.start, places),
            namespaces: serializeScope(scope),
            markerPosition: position,
            coveredBy,
          });
        }
      }
      if (element.name === 'w:p') {
        const index = stream.paragraphs.length;
        stream.paragraphs.push({ place: placeAt(part, element.start, places), comments: new Set() });
        paragraphs.push({ paraId: w14ParaIdOf(open, w14Prefixes(xml)), nodes: [], markers: [], index, tokens: [] });
      }
      const container = containerOf(element.name);
      if (container) containers.push({ kind: container, id: nextContainerId++ });
      const inner = withDeclarationsOf(scope, open);
      element.children.forEach((child) => visit(child, next, element.name, ins, del, inner));
      if (container) {
        containers.pop();
        // A table, text box or note between two paragraphs: they are not adjacent, a mark never joins them.
        containers[containers.length - 1]!.lastMark = undefined;
      }
      if (element.name === 'w:p') {
        const done = paragraphs.pop()!;
        const currentContainer = containers[containers.length - 1]!;
        const prevMark = currentContainer.lastMark;
        currentContainer.lastMark = done.markDel ?? done.markIns;
        for (const id of openRanges) stream.paragraphs[done.index].comments.add(id);
        for (const { position, at } of done.markers) {
          position.after = done.nodes.slice(at);
          // The change on the mark that ends this paragraph (or the preceding paragraph in the same container):
          // deciding it joins the two paragraphs, and the merged paragraph may carry either paraId.
          position.markChange = done.markDel ?? done.markIns;
          position.prevMarkChange = prevMark;
        }
        // The paragraph's tokens, then its mark (where the paragraph ends, in which container). A paragraph whose every
        // character is an own insertion and whose mark carries no change of its own, after a paragraph whose mark is not
        // an own insertion either (a proposed paragraph written so; folio marks the mark before it), may
        // be a proposed paragraph: its mark is `implicitOwn`.
        const characters = done.tokens.filter((token) => token.kind === 'text' && token.paragraph === done.index);
        const implicitOwn = !done.markIns && !done.markDel && !previousMarkOwn && characters.length > 0 && characters.every((token) => token.ins?.own)
          ? characters[0].ins!.key.revisionId ?? '' : undefined;
        previousMarkOwn = Boolean(done.markIns?.own);
        done.tokens.push({ kind: 'mark', text: currentContainer.kind, containerId: currentContainer.id, paragraph: done.index, ins: done.markIns, del: done.markDel, implicitOwn });
        const outer = paragraphs[paragraphs.length - 1];
        (outer ? outer.tokens : stream.tokens).push(...done.tokens);
      }
    };
    indexXmlElements(xml).forEach((element) => visit(element, [], '', undefined, undefined, new Map()));
    for (const position of partMarkers) position.after ??= [];
  }
  return found;
}

/**
 * R5b-D: one token of a part read in document order: a run of characters of one paragraph (a tab or break is one
 * control character), the mark that ends a paragraph (with its container: body, cell, text box, note), or a marker of
 * a foreign comment (its element and comment id, and whether it stands in a paragraph or between paragraphs).
 */
interface StreamToken {
  kind: 'text' | 'mark' | 'marker';
  text: string;
  /** The container instance of a paragraph mark (so adjacent table cells never join across cell boundaries). */
  containerId?: number;
  /** The paragraph (index into RangeStream.paragraphs); -1 for a marker between paragraphs. */
  paragraph: number;
  ins?: RangeRevision;
  del?: RangeRevision;
  commentId?: string;
  /** A mark with no change of its own that ends a paragraph of own insertions only: the first one's w:id. */
  implicitOwn?: string;
}

interface RangeStream {
  part: string;
  tokens: StreamToken[];
  /** Per paragraph: its anchor (document.xml) or part place, and the foreign comments with a marker in it. */
  paragraphs: Array<{ place: string; comments: Set<string> }>;
  /** Every own insertion of the part (an insertion that was there before an operation is not a new proposal). */
  ownInsertionIds: ReadonlySet<string>;
  /** Every insertion and deletion of the part (`w:ins:12`): a change listed as resolved that is still here was not. */
  revisions: ReadonlySet<string>;
}

function keyMatches(element: { part: string; name: string; revisionId?: string; author: string }, key: ForeignChangeKey): boolean {
  return element.revisionId === key.revisionId && element.part === key.part && element.name === key.name && element.author === key.author;
}

/**
 * R2h (finding 2): the insertion or deletion that directly contains a revision this action resolves, during one
 * comparison. Its content changes with the nested revision (Bob's deletion inside Alice's insertion); the folio
 * session's post-condition checks the container's remaining text and place exactly.
 */
let resolvedContainers: readonly ForeignChangeKey[] = [];
/** R2h: only for the folio engine (canonical comparison), whose post-condition checks every decision's text. */
let nestedGoesWithOuter = false;

function isExempt(element: ForeignElement, resolved: readonly ForeignChangeKey[]): boolean {
  if (element.kind === 'comment-marker' || element.unrecordedAuthor || element.conflictingAuthors) return false;
  if (resolved.some((key) => keyMatches(element, key))) return true;
  if (resolvedContainers.some((key) => keyMatches(element, key))) return true;
  // R2h (finding 3): a revision nested in an insertion or deletion this action resolves goes with it when the outer
  // one's content is removed (an insertion rejected, a deletion accepted). The folio session's post-condition checks
  // that the text after the decision is exactly the one with the resolved revisions applied.
  return nestedGoesWithOuter &&
    element.coveredBy.some((up) => (up.name === 'w:ins' || up.name === 'w:del') && resolved.some((key) => keyMatches(up, key)));
}

function isCommentMaterial(element: ForeignElement): boolean {
  return element.kind === 'comment-marker' || element.name === 'w:comment' || /\/comments/i.test(element.part);
}

const FRAGMENT_NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
].join(' ');

/** The namespace bindings in scope (prefix, "" for the default namespace -> quoted URI as written). */
type NamespaceScope = ReadonlyMap<string, string>;

/**
 * R7a-B3: the bindings in scope AT the element: the declarations of the root of the part and of every ancestor, the
 * nearest winning, default namespace included. A fragment cut out of its part is read with exactly these, so a prefix
 * or a default namespace bound on an ancestor means what the file says (a comment from Word with a drawing uses `wp:`,
 * `pic:`, `a:` declared on the root of comments.xml only).
 */
/**
 * R7a-E: the attributes of an open tag (or of a serialized scope), read one after another, so the value of one attribute
 * is consumed whole and text inside it (`x:note='xml:space="default"'`) is never read as an attribute of its own.
 */
function attributesOf(text: string): Array<[name: string, quotedValue: string]> {
  // XML whitespace only (S ::= #x20 | #x9 | #xD | #xA): JavaScript's \s also matches characters XML allows in names (U+1680).
  const start = text.startsWith('<') ? (/^<[^ \t\r\n/>]+/.exec(text)?.[0].length ?? 0) : 0;
  return [...text.slice(start).matchAll(/([^ \t\r\n=<>/"']+)[ \t\r\n]*=[ \t\r\n]*("[^"]*"|'[^']*')/g)].map((match) => [match[1], match[2]]);
}

export function withDeclarationsOf(scope: NamespaceScope, openTag: string): NamespaceScope {
  if (!openTag.includes('xmlns') && !openTag.includes('xml:space')) return scope;
  let next: Map<string, string> | null = null;
  for (const [name, value] of attributesOf(openTag)) {
    // R7a-D2: xml:space is inherited like a binding; it decides whether whitespace between elements is content.
    const key = name === 'xml:space' ? 'xml:space' : name === 'xmlns' ? '' : name.startsWith('xmlns:') ? name.slice(6) : null;
    if (key === null) continue;
    next ??= new Map(scope);
    next.set(key, value);
  }
  return next ?? scope;
}

export const serializeScope = (scope: NamespaceScope): string =>
  [...scope].map(([prefix, uri]) => (prefix === 'xml:space' ? `xml:space=${uri}` : prefix ? `xmlns:${prefix}=${uri}` : `xmlns=${uri}`)).join(' ');

/** The fixed declarations, then the ones in scope (a prefix the file declares keeps the file's namespace). */
function fragmentNamespaces(inScope: string): string {
  const declarations = new Map<string, string>();
  let space: string | undefined;
  for (const text of [FRAGMENT_NAMESPACES, inScope]) {
    for (const [name, value] of attributesOf(text)) {
      if (name === 'xml:space') space = value;
      else if (name === 'xmlns') declarations.set('', value);
      else if (name.startsWith('xmlns:')) declarations.set(name.slice(6), value);
    }
  }
  return `${serializeScope(declarations)}${space ? ` xml:space=${space}` : ''}`;
}

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const wordTag = (name: string): string => `{${WORD_NS}}${name}`;

/**
 * folio gives the run of a comment's own reference mark the style CommentReference. R7a-3: Word names that style by the
 * language of its interface ("a5", "Odwoaniedokomentarza", ...), so the character style of the mark is not part of the
 * comment's identity. R7a-B4: only for a run whose children are exactly an rPr and w:annotationRef, and an rPr that is empty
 * or holds nothing but w:rStyle; any other property (a colour, a tracked rPrChange) and any other child of the run stay.
 * R5-1: such a run, once it holds nothing but the mark, is dropped from the identity altogether.
 * Works on the parsed tree, so it does not depend on the prefix the file uses for the Word namespace.
 */
function withoutMarkStyle(element: XmlElement, insideComment = false): void {
  const inComment = insideComment || element.tag === wordTag('comment');
  element.children.forEach((child) => withoutMarkStyle(child, inComment));
  // R5-1: the run that holds only the mark is not part of the identity at all. folio gives every comment paragraph that run
  // when it saves; a comment written without it (python-docx, converters, the hub's sample contracts) would otherwise look
  // changed, and every later write of the document would be refused.
  const isBareMark = (child: XmlElement): boolean =>
    child.tag === wordTag('r') && child.children.length === 1 && child.children[0].tag === wordTag('annotationRef');
  // Google Docs exports put content-less runs (e.g. `<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r>`, no text or other
  // content) inside blank paragraphs of multi-paragraph comments and trailing inside `w:ins`/`w:del`; folio drops
  // those content-less runs when saving. Any run with text, content children, or a tracked `w:rPrChange` stays.
  const isEmptyRun = (child: XmlElement): boolean =>
    child.tag === wordTag('r') &&
    child.text === '' &&
    child.children.every((grand) => grand.tag === wordTag('rPr') && !grand.children.some((prop) => prop.tag === wordTag('rPrChange')));
  const isRevisionWrapper =
    element.tag === wordTag('ins') || element.tag === wordTag('del') || element.tag === wordTag('moveFrom') || element.tag === wordTag('moveTo');
  const allowEmptyRunDrop =
    (inComment && element.tag === wordTag('p')) ||
    (isRevisionWrapper && element.children.some((child) => !isEmptyRun(child)));
  const dropChild = (child: XmlElement): boolean => isBareMark(child) || (allowEmptyRunDrop && isEmptyRun(child));
  if (element.children.some(dropChild)) {
    element.children = element.children.filter((child) => !dropChild(child));
    if (element.order) element.order = element.order.filter((node) => typeof node === 'string' || !dropChild(node));
  }
  if (element.tag !== wordTag('r') || element.children.length !== 2) return;
  const [first, second] = element.children;
  if (first.tag !== wordTag('rPr') || (second.tag !== wordTag('annotationRef') && second.tag !== wordTag('commentReference'))) return;
  const onlyStyle = first.attrs.length === 0 && (first.children.length === 0 || (first.children.length === 1 && first.children[0].tag === wordTag('rStyle')));
  if (onlyStyle) {
    element.children = [second];
    element.order = [second];
  }
}

/**
 * Folio's own bookkeeping on a foreign element (attributes in a `urn:stella:folio` namespace, such as `folio:keptCut` on a
 * comment marker folio kept when it removed the insertion around it) is no part of the other author's work: it is
 * stripped from every file that leaves the hub (folio-markup.ts), so it is not part of the element's identity either.
 */
function withoutFolioBookkeeping(element: XmlElement): void {
  element.attrs = element.attrs.filter(([name]) => !(name.startsWith('{') && isFolioNamespace(name.slice(1, name.indexOf('}')))));
  for (const child of element.children) withoutFolioBookkeeping(child);
}

/** Run and paragraph properties of type ST_OnOff (ECMA-376 §17.3.1, §17.3.2): `<w:i/>`, `<w:i w:val="1"/>` and `<w:i w:val="true"/>` are the same. */
const ON_OFF_PROPERTIES = new Set([
  'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof',
  'snapToGrid', 'vanish', 'webHidden', 'rtl', 'cs', 'specVanish', 'oMath',
  'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'suppressLineNumbers', 'suppressAutoHyphens', 'kinsoku',
  'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'contextualSpacing',
  'mirrorIndents', 'suppressOverlap',
].map((name) => wordTag(name)));
const PROPERTY_CONTAINERS = new Set(['rPr', 'pPr'].map((name) => wordTag(name)));

/**
 * The spelling of an on/off property is not its meaning: folio writes `<w:i/>` where Google Docs wrote
 * `<w:i w:val="1"/>` when it re-serialises a paragraph, and the other author's change must not count as changed for it.
 * "true"/"on"/"1" become the absent value, "false"/"off"/"0" become "0"; anything else stays as written.
 */
function withOnOffSpelledOneWay(element: XmlElement): void {
  if (PROPERTY_CONTAINERS.has(element.tag)) {
    for (const child of element.children) {
      if (!ON_OFF_PROPERTIES.has(child.tag)) continue;
      const valName = wordTag('val');
      child.attrs = child.attrs.flatMap(([name, value]): Array<[string, string]> => {
        if (name !== valName) return [[name, value]];
        const v = value.trim().toLowerCase();
        if (v === '1' || v === 'true' || v === 'on') return [];
        if (v === '0' || v === 'false' || v === 'off') return [[name, '0']];
        return [[name, value]];
      });
    }
  }
  for (const child of element.children) withOnOffSpelledOneWay(child);
}

/**
 * Canonical identity of a foreign element (owner decision 1, R2): the same element names, attributes (with w:id,
 * w:author, w:date; without w:rsid*, w14:paraId, w14:textId), text of every element and run properties as a set. Falls
 * back to the exact bytes when the fragment cannot be read with the bindings it was given (an undeclared prefix).
 */
export const canonicalForeignXml = (outerXml: string): string => canonicalForeignXmlIn(outerXml);

/** As canonicalForeignXml, for a fragment that uses the bindings in scope at its place in the part (`ForeignElement.namespaces`). */
export function canonicalForeignXmlIn(outerXml: string, inScope = ''): string {
  try {
    // R7a-C3: the wrapper only carries the bindings in scope; it is not part of the identity (its own name would change with
    // a default namespace), and neither are the declarations: the element is compared by its resolved names, attributes and
    // content in document order (text and elements, mixed content included).
    const wrapper = parseXml(`<lexdocx-fragment ${fragmentNamespaces(inScope)}>${outerXml}</lexdocx-fragment>`);
    const element = wrapper.children[0];
    withoutFolioBookkeeping(element);
    withOnOffSpelledOneWay(element);
    withoutMarkStyle(element);
    return canonicalizeElement(element, [], true, wrapper.attrs.some(([name, value]) => name === '{http://www.w3.org/XML/1998/namespace}space' && value === 'preserve'));
  } catch {
    return outerXml;
  }
}

function elementBag(
  elements: readonly ForeignElement[],
  resolved: readonly ForeignChangeKey[],
  dropComments: boolean,
  canonical = false,
  view: View = 'before',
  edit?: { operation: OperationEdit; side: 'before' | 'after' },
): Map<string, { count: number; sample: ForeignElement }> {
  const bag = new Map<string, { count: number; sample: ForeignElement }>();
  for (const element of elements) {
    if (dropComments && isCommentMaterial(element)) continue;
    if (isExempt(element, resolved)) continue;
    // A comment marker is compared canonically on both engines (its quoting is not its identity, S2) and with its
    // character offset in the paragraph (B2); the paragraph itself is checked by paraId below.
    const marker = element.kind === 'comment-marker';
    const position = !element.markerPosition || view === 'plain' ? ''
      : view === 'edit' ? `\0${editedOffset(element, edit)}`
      : `\0${markerOffset(element.markerPosition.before, resolved, view)}`;
    const key = `${element.part}\0${canonical || marker ? canonicalForeignXmlIn(element.outerXml, element.namespaces) : element.outerXml}${position}`;
    const row = bag.get(key);
    if (row) row.count += 1;
    else bag.set(key, { count: 1, sample: element });
  }
  return bag;
}

export function foreignInvariantSentence(author: string, place: string): string {
  const name = author.trim() ? author : 'autor nieznany';
  return `nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (${name}) w miejscu ${place}.`;
}

/**
 * Byte-for-byte equality of foreign elements, except changes this action resolved. With `canonical` (the folio
 * engine, which rewrites the paragraph it edits) the elements are compared in their canonical form instead.
 */
export function describeForeignInvariantViolation(
  before: readonly ForeignElement[],
  after: readonly ForeignElement[],
  resolved: readonly ForeignChangeKey[],
  options: { dropComments?: boolean; allowAddedCopies?: boolean; canonical?: boolean; edit?: OperationEdit } = {},
): string | null {
  nestedGoesWithOuter = options.canonical === true;
  resolvedContainers = !nestedGoesWithOuter ? [] : before
    .filter((element) => element.kind !== 'comment-marker' && resolved.some((key) => keyMatches(element, key)))
    .flatMap((element) => element.coveredBy.slice(-1).filter((up) => up.name === 'w:ins' || up.name === 'w:del'));
  try {
    return describeViolation(before, after, resolved, options);
  } finally {
    resolvedContainers = [];
    nestedGoesWithOuter = false;
  }
}

function describeViolation(
  before: readonly ForeignElement[],
  after: readonly ForeignElement[],
  resolved: readonly ForeignChangeKey[],
  options: { dropComments?: boolean; allowAddedCopies?: boolean; canonical?: boolean; edit?: OperationEdit },
): string | null {
  // The text a foreign comment covers must stay the same, read either without the own changes (a new proposal or a
  // rejection) or with them accepted (an acceptance); a range that moved or collapsed fails both readings.
  // A marker keeps its place if one reading agrees: without own/resolved insertions (a tracked proposal, a
  // rejection), without such deletions (an acceptance), or shifted by the operation's own edit (R2e: draft mode,
  // where the edit leaves no tracked markup to discount).
  // R2f (item 2): with the operation's edit (draft mode, untracked) the only reading is the exact one — a marker after
  // the edit moves by its length change, one before it stays. "Unchanged" is not accepted for a marker after the edit.
  // R5b-C: an export may add copies of markers (redline); it keeps the readings below. Every other operation is checked
  // by what each foreign comment range covers (rangeInvariant), which does not depend on a reading.
  if (!options.allowAddedCopies) {
    const dropComments = options.dropComments === true;
    if (options.edit) {
      // Draft mode: the untracked edit moves plain text of its paragraph; its exact reading places the markers there
      // (deleted text counted), the invariant checks every other paragraph, the counts and the own insertions.
      const exact = compareBags(before, after, resolved, options, 'edit');
      return (exact && markerCrossedByEdit(before, after, options.edit)) ?? exact ??
        rangeInvariant(before, after, resolved, dropComments, options.edit) ?? markerMovedToAnotherParagraph(before, after, dropComments, resolved);
    }
    return compareBags(before, after, resolved, options, 'plain') ??
      rangeInvariant(before, after, resolved, dropComments) ?? markerMovedToAnotherParagraph(before, after, dropComments, resolved);
  }
  if (options.edit) {
    const exact = compareBags(before, after, resolved, options, 'edit');
    return (exact && markerCrossedByEdit(before, after, options.edit)) ??
      exact ?? markerMovedToAnotherParagraph(before, after, options.dropComments === true, resolved);
  }
  const first = compareBags(before, after, resolved, options, 'before');
  const bags = !first || !after.some((element) => element.markerPosition)
    ? first
    : compareBags(before, after, resolved, options, 'after') === null ? null : first;
  return bags ?? markerMovedToAnotherParagraph(before, after, options.dropComments === true, resolved);
}

type View = 'before' | 'after' | 'edit' | 'plain';

/**
 * R2e: the marker's visible offset (the text inspect_document shows, without deleted text) plus the count of tabs and
 * breaks before it. Before the operation, a marker in the edited anchor at or after the edit's end moves by the
 * edit's length change; one at or before its start stays. After the operation the offset is read as it is.
 * R5b-D: and the count of deleted characters before it (the untracked edit does not change deleted text).
 */
function editedOffset(element: ForeignElement, edit?: { operation: OperationEdit; side: 'before' | 'after' }): string {
  const nodes = element.markerPosition?.before ?? [];
  const visible = nodes.filter((node) => !node.del && !node.oneChar).reduce((sum, node) => sum + node.length, 0);
  const oneChars = nodes.filter((node) => !node.del && node.oneChar).length;
  let offset = visible;
  let ones = oneChars;
  if (edit?.side === 'before') {
    const ops = edit.operation.batch ?? [edit.operation];
    const matched = ops.find((op) => !op.newParagraph && op.anchorId === element.place);
    if (matched) {
      const { start, end, delta, oneCharDelta = 0 } = matched;
      if (visible >= end && visible > start) {
        offset = visible + delta;
        ones = oneChars + oneCharDelta;
      }
    }
  }
  // R5b-D (G2): the deleted characters before the marker too; a marker moved past a deletion has moved.
  const deleted = nodes.filter((node) => node.del).reduce((sum, node) => sum + node.length, 0);
  return `${offset}:${ones}:${deleted}`;
}

/**
 * R2f (item 3): a foreign comment marker that stood on the edge of the edited range (at its start or its end) and now
 * stands on the other side of the new text — the comment would cover different text. Visible offsets only.
 */
function markerCrossedByEdit(before: readonly ForeignElement[], after: readonly ForeignElement[], edit: OperationEdit): string | null {
  const visible = (element: ForeignElement) =>
    (element.markerPosition?.before ?? []).filter((node) => !node.del && !node.oneChar).reduce((sum, node) => sum + node.length, 0);
  const key = (element: ForeignElement) => `${element.part}\0${canonicalForeignXmlIn(element.outerXml, element.namespaces)}`;
  const ops = edit.batch ?? [edit];
  for (const op of ops) {
    if (op.newParagraph || op.substitutions || op.start === op.end) continue;
    const afterPlace = op.afterAnchorId ?? op.anchorId;
    const newEnd = op.end + op.delta;
    for (const element of before) {
      if (element.kind !== 'comment-marker' || element.place !== op.anchorId) continue;
      const was = visible(element);
      const crossedTo = was === op.end ? op.start : was === op.start ? newEnd : undefined;
      if (crossedTo === undefined) continue;
      const now = after.filter((other) => other.kind === 'comment-marker' && other.place === afterPlace && key(other) === key(element));
      if (now.length === 1 && visible(now[0]) === crossedTo && crossedTo !== (was === op.end ? newEnd : op.start)) {
        const name = element.author.trim() ? element.author : 'autor nieznany';
        return `nie zastosowano: w trybie roboczym silnik folio postawiłby nowy tekst po drugiej stronie granicy komentarza innego autora (${name}) w miejscu ${element.place}, więc komentarz objąłby inny tekst (sprawdzono położenie znaczników komentarza na granicy zmienianego zakresu); w trybie recenzji ta sama zmiana jest zapisywana jako śledzona.`;
      }
    }
  }
  return null;
}

/**
 * R5b-D: what every foreign comment range covers, compared before and after, without any reading's fallback.
 * Each part with a marker of a known foreign comment (one that had a marker before, in any part) is read as a stream
 * (RangeStream): the characters of every paragraph that holds a marker of a known comment, the mark that ends every
 * paragraph (with its container), and the markers. Each token is
 * - own: an own insertion that stays open (and, after the operation, any own insertion): not original text, left out;
 * - optional (before the operation only): a change this operation resolves, own or another author's: present after it
 *   (an insertion accepted, a deletion rejected) or gone (an insertion rejected, a deletion accepted), decided for each
 *   change on its own, so one operation may accept some and reject others; a change listed as resolved that is still
 *   in the part after the operation was not resolved;
 * - fixed: everything else (plain text, deleted text, another author's open change, a marker, a paragraph mark).
 * 1. The stream before, each resolved change present or gone, must be exactly the stream after: the same characters,
 *    the same paragraph marks in the same containers, every marker between the same characters and in the same
 *    paragraph (its ordinal among the paragraphs that are not own; a paragraph an own insertion proposes is left out,
 *    so a new paragraph moves nothing). A marker between paragraphs is not one inside a paragraph.
 * 2. At every marker, the own insertions that stood right at it before (nearest first, up to the first character that
 *    is not an own insertion; a resolved change that is gone is passed over) stand right at it after, with the same
 *    w:id and text. A new own insertion of this operation may stand at a marker (a new proposal is not a move): it is
 *    passed over after the operation.
 * The number of markers of each known comment is the same before and after, in every part.
 * Draft mode (`edit`): the untracked edit moves plain text of its paragraph, so that paragraph's characters are left
 * out here (its markers are placed by the exact edit reading); every other paragraph is compared as above.
 */
function rangeInvariant(
  before: readonly ForeignElement[],
  after: readonly ForeignElement[],
  resolved: readonly ForeignChangeKey[],
  dropComments: boolean,
  edit?: OperationEdit,
): string | null {
  if (dropComments) return null;
  const commentId = (element: ForeignElement) => xmlAttribute(element.outerXml, 'w:id') ?? '';
  const isMarker = (element: ForeignElement) => element.kind === 'comment-marker' && element.markerPosition !== undefined;
  // A comment is known by its w:id across all parts; a foreign comment with no marker before (a new one, e.g. written
  // in the window) has nothing to keep.
  const known = new Set(before.filter(isMarker).map(commentId));
  const markerKey = (element: ForeignElement) => `${element.part}\0${canonicalForeignXmlIn(element.outerXml, element.namespaces)}`;
  const counts = (list: readonly ForeignElement[]) => {
    const byKey = new Map<string, { count: number; sample: ForeignElement }>();
    for (const element of list) {
      if (!isMarker(element) || !known.has(commentId(element))) continue;
      const row = byKey.get(markerKey(element));
      if (row) row.count += 1;
      else byKey.set(markerKey(element), { count: 1, sample: element });
    }
    return byKey;
  };
  const was = counts(before);
  const now = counts(after);
  for (const k of new Set([...was.keys(), ...now.keys()])) {
    if ((was.get(k)?.count ?? 0) !== (now.get(k)?.count ?? 0)) {
      const { sample } = (was.get(k) ?? now.get(k))!;
      return foreignInvariantSentence(sample.author, sample.place);
    }
  }
  const streams = (list: readonly ForeignElement[]) => {
    const byPart = new Map<string, { stream: RangeStream; sample: ForeignElement }>();
    for (const element of list) {
      const stream = element.markerPosition?.stream;
      if (isMarker(element) && stream && known.has(commentId(element)) && !byPart.has(element.part)) byPart.set(element.part, { stream, sample: element });
    }
    return byPart;
  };
  const left = streams(before);
  const right = streams(after);
  for (const part of new Set([...left.keys(), ...right.keys()])) {
    const sample = (left.get(part) ?? right.get(part))!.sample;
    const a = left.get(part)?.stream;
    const b = right.get(part)?.stream;
    if (!a || !b || !sameRanges(a, b, resolved, known, edit)) return foreignInvariantSentence(sample.author, sample.place);
  }
  return null;
}

type Status = 'fixed' | 'optional' | 'own' | 'skip';
interface Unit {
  symbol: string;
  status: Status;
  text: string;
  group: string;
  ownId?: string;
  marker?: boolean;
  commentId?: string;
  /** The end of a paragraph: the own insertions at a marker never reach across it. */
  paragraphEnd?: boolean;
  /** An own insertion that a deletion this operation resolves covers (before it): accepted, it is gone. */
  mayGo?: boolean;
}

/** At most this many readings (positions in the stream before) are followed at once; more is a refusal. */
const MAX_READINGS = 4096;
/** At most this many readings of the own insertions at one marker; more is a refusal. */
const MAX_SIDES = 64;

function sameRanges(
  before: RangeStream,
  after: RangeStream,
  resolved: readonly ForeignChangeKey[],
  known: ReadonlySet<string>,
  edit?: OperationEdit,
): boolean {
  const isResolved = (revision: RangeRevision | undefined) => Boolean(revision &&
    !after.revisions.has(`${revision.key.name}:${revision.key.revisionId}`) &&
    resolved.some((r) => r.part === revision.key.part && r.name === revision.key.name && r.revisionId === revision.key.revisionId));
  const groupOf = (revision: RangeRevision) => `${revision.key.name}:${revision.key.revisionId ?? ''}:${revision.key.author}`;
  // R5b-E (E5): the paragraphs in which this operation resolves a change; only there may a paragraph of own insertions
  // stop being one.
  const decided = new Set(before.tokens.filter((token) => isResolved(token.ins) || isResolved(token.del)).map((token) => token.paragraph));
  const expand = (stream: RangeStream, side: 'before' | 'after'): Unit[] => {
    const units: Unit[] = [];
    const included = stream.paragraphs.map((paragraph) => [...paragraph.comments].some((id) => known.has(id)));
    // R5b-E (E2): the untracked paragraph(s) a draft-mode operation added (after it only).
    const editOps = edit ? (edit.batch ?? [edit]) : [];
    const addedAnchors = side === 'after' && stream.part === 'word/document.xml'
      ? new Set(editOps.filter((op) => op.newParagraph).map((op) => op.afterAnchorId ?? op.anchorId))
      : undefined;
    const editedAnchors = stream.part === 'word/document.xml'
      ? new Set(
          editOps
            .filter((op) => !op.newParagraph && !op.substitutions && op.anchorId)
            .map((op) => (side === 'after' ? (op.afterAnchorId ?? op.anchorId) : op.anchorId)),
        )
      : undefined;
    // A paragraph mark this operation resolves (a deleted mark accepted, a proposed one rejected) may join its
    // paragraph with the next one in the same container instance:
    // - joinedAfter: P1 holds a comment and its resolved mark may merge P2's text after P1's text;
    // - joinedBefore (D15 / Candy): P1 holds no comment, its resolved mark may merge P1's text before P2's text
    //   into P2 which holds a comment (leaving P2's comment range text and markers unchanged).
    const joinedAfter = new Set<number>();
    const joinedBefore = new Set<number>();
    if (side === 'before') {
      const marks = stream.tokens.filter((token) => token.kind === 'mark');
      for (let m = 0; m + 1 < marks.length; m += 1) {
        const cur = marks[m]!;
        const next = marks[m + 1]!;
        if (cur.containerId !== next.containerId) continue;
        if ((included[cur.paragraph] || joinedAfter.has(cur.paragraph)) && (isResolved(cur.ins) || isResolved(cur.del)) && !included[next.paragraph]) {
          joinedAfter.add(next.paragraph);
        }
      }
      for (let m = marks.length - 2; m >= 0; m -= 1) {
        const cur = marks[m]!;
        const next = marks[m + 1]!;
        if (cur.containerId !== next.containerId) continue;
        if ((included[next.paragraph] || joinedBefore.has(next.paragraph)) && (isResolved(cur.ins) || isResolved(cur.del)) && !included[cur.paragraph]) {
          joinedBefore.add(cur.paragraph);
        }
      }
    }
    for (const token of stream.tokens) {
      if (token.kind === 'marker') {
        if (token.commentId && known.has(token.commentId)) units.push({ symbol: `m${token.text}`, status: 'fixed', text: '', group: '', marker: true, commentId: token.commentId });
        continue;
      }
      const joined = side === 'before' && (joinedAfter.has(token.paragraph) || joinedBefore.has(token.paragraph));
      if (token.kind === 'text' && !included[token.paragraph] && !joined) continue;
      let status: Status = 'fixed';
      let group = '';
      let ownId: string | undefined;
      let mayGo = false;
      if (token.implicitOwn !== undefined) {
        // A paragraph that may be an own proposal: after the operation it is one (left out); before it, its mark may
        // stay (its text was accepted, or another change came into it) or not, but only where this operation decides
        // a change (E5); elsewhere it is an own proposal on both sides.
        status = side === 'before' && decided.has(token.paragraph) ? 'optional' : 'own';
        ownId = token.implicitOwn;
        group = `implicit:${token.paragraph}`;
      } else if (token.ins?.own && (side === 'after' || !isResolved(token.ins))) {
        status = 'own';
        ownId = token.ins.key.revisionId ?? '';
        // E3: a deletion of it (another author's, the lawyer's) that this operation accepts takes it away.
        if (side === 'before' && isResolved(token.del)) {
          mayGo = true;
          group = groupOf(token.del!);
        }
      } else if (side === 'before' && (isResolved(token.ins) || isResolved(token.del))) {
        status = 'optional';
        group = groupOf(isResolved(token.ins) ? token.ins! : token.del!);
      }
      // Draft mode: the untracked edit rewrites the plain text of its paragraph (the exact edit reading places the
      // markers there); the paragraph's mark and the own insertions in it are compared as everywhere else.
      if (editedAnchors && editedAnchors.size > 0 && token.kind === 'text' && status !== 'own' &&
        editedAnchors.has(stream.paragraphs[token.paragraph]?.place ?? '')) {
        status = 'skip';
      }
      if (addedAnchors && addedAnchors.size > 0 && addedAnchors.has(stream.paragraphs[token.paragraph]?.place ?? '')) status = 'skip';
      if (joined && token.kind === 'text' && status === 'fixed') {
        status = 'optional';
        group = `${joinedBefore.has(token.paragraph) ? 'join-before' : 'join'}:${token.paragraph}`;
      }
      if (token.kind === 'mark') units.push({ symbol: `p${token.text}`, status, text: '\u2029', group, ownId, paragraphEnd: true });
      // F3: a typography pass replaces plain characters one for one: a plain character matches any plain character.
      else if (edit?.substitutions && status === 'fixed' && !token.del && !token.ins) for (const character of token.text) units.push({ symbol: 'c', status, text: character, group, ownId, mayGo });
      else for (const character of token.text) units.push({ symbol: `c${character}`, status, text: character, group, ownId, mayGo });
    }
    return units;
  };
  const was = expand(before, 'before');
  const now = expand(after, 'after');

  const serialize = (runs: Array<[string, string]>) => JSON.stringify(runs);
  const add = (runs: Array<[string, string]>, id: string, text: string, step: number) => {
    const last = runs[runs.length - 1];
    if (last && last[0] === id) last[1] = step < 0 ? text + last[1] : last[1] + text;
    else runs.push([id, text]);
  };

  const matchProjected = (wasUnits: readonly Unit[], nowUnits: readonly Unit[]): boolean => {
    // 1. The stream before, each resolved change present or gone (a whole contiguous piece at once), is the stream after.
    const left = wasUnits.map((unit, index) => ({ unit, index })).filter(({ unit }) => unit.status === 'fixed' || unit.status === 'optional');
    const right = nowUnits.filter((unit) => unit.status === 'fixed');
    // The end of the optional piece that starts at i (the same change, contiguous in the compared stream).
    const pieceEnd = new Map<number, number>();
    for (let i = 0; i < left.length;) {
      const { unit } = left[i];
      if (unit.status !== 'optional') { i += 1; continue; }
      let j = i + 1;
      while (j < left.length && left[j].unit.status === 'optional' && left[j].unit.group === unit.group) j += 1;
      pieceEnd.set(i, j);
      i = j;
    }
    const close = (positions: Set<number>): Set<number> => {
      const queue = [...positions];
      while (queue.length) {
        const end = pieceEnd.get(queue.pop()!);
        if (end !== undefined && !positions.has(end)) {
          positions.add(end);
          queue.push(end);
        }
      }
      return positions;
    };
    let positions = close(new Set([0]));
    for (const unit of right) {
      const next = new Set<number>();
      for (const i of positions) if (i < left.length && left[i].unit.symbol === unit.symbol) next.add(i + 1);
      if (next.size === 0 || next.size > MAX_READINGS) return false;
      positions = close(next);
    }
    if (!positions.has(left.length)) return false;

    // 2. The own insertions at every marker (markers are fixed, so the i-th marker before is the i-th after).
    const markersBefore = wasUnits.map((unit, index) => (unit.marker ? index : -1)).filter((index) => index >= 0);
    const markersAfter = nowUnits.map((unit, index) => (unit.marker ? index : -1)).filter((index) => index >= 0);
    /** Every reading before the operation: a resolved change at the marker either stays (it stops the run) or is gone. */
    const sideBefore = (from: number, step: number): Set<string> | null => {
      const readings = new Set<string>();
      const walk = (i: number, runs: Array<[string, string]>): void => {
        if (readings.size > MAX_SIDES) return;
        for (; i >= 0 && i < wasUnits.length; i += step) {
          const unit = wasUnits[i];
          if (unit.paragraphEnd) {
            // A resolved paragraph mark may disappear and join the two paragraphs; otherwise own insertions end at the mark (E1).
            if (unit.status === 'optional') walk(i + step, runs.map(([id, text]) => [id, text] as [string, string]));
            break;
          }
          if (unit.status === 'own') {
            if (unit.mayGo && (i === from + step || !wasUnits[i - step].mayGo || wasUnits[i - step].group !== unit.group)) {
              // E3: the deletion accepted: the whole piece is gone; rejected: it stays an own insertion.
              let j = i;
              while (j >= 0 && j < wasUnits.length && wasUnits[j].mayGo && wasUnits[j].group === unit.group) j += step;
              walk(j, runs.map(([id, text]) => [id, text] as [string, string]));
            }
            add(runs, unit.ownId!, unit.text, step);
            continue;
          }
          if (unit.status === 'optional') {
            // Gone: the whole piece of this change is passed over; present: it is original text and ends the run.
            let j = i;
            while (j >= 0 && j < wasUnits.length && wasUnits[j].status === 'optional' && wasUnits[j].group === unit.group) j += step;
            walk(j, runs.map(([id, text]) => [id, text] as [string, string]));
          }
          break;
        }
        readings.add(serialize(runs));
      };
      walk(from + step, []);
      return readings.size > MAX_SIDES ? null : readings;
    };
    /** After the operation: the own insertions at the marker that were there before (a new proposal is passed over). */
    const sideAfter = (from: number, step: number): string => {
      const runs: Array<[string, string]> = [];
      for (let i = from + step; i >= 0 && i < nowUnits.length && nowUnits[i].status === 'own' && !nowUnits[i].paragraphEnd; i += step) {
        if (before.ownInsertionIds.has(nowUnits[i].ownId!)) add(runs, nowUnits[i].ownId!, nowUnits[i].text, step);
      }
      return serialize(runs);
    };
    for (let k = 0; k < markersBefore.length; k++) {
      for (const step of [-1, 1]) {
        const readings = sideBefore(markersBefore[k], step);
        if (!readings || !readings.has(sideAfter(markersAfter[k], step))) return false;
      }
    }
    return true;
  };

  if (matchProjected(was, now)) return true;
  if (resolved.length === 0) return false;
  // D15: a decision that removes all the text a foreign comment covers collapses that comment to a point, and comments
  // collapsing to the same point are written one after another (<Start/><End/><Ref/>), not interleaved. Only such
  // collapsed comments may change order: every other comment keeps its markers' order and overlap relative to the text
  // and to each other (one match over all of them together), and each collapsed comment is matched on its own.
  const range = (list: readonly Unit[], cid: string): { start: number; end: number } | undefined => {
    const start = list.findIndex((unit) => unit.marker && unit.commentId === cid && unit.symbol.startsWith('mw:commentRangeStart:'));
    const end = list.findIndex((unit) => unit.marker && unit.commentId === cid && unit.symbol.startsWith('mw:commentRangeEnd:'));
    return start >= 0 && end > start ? { start, end } : undefined;
  };
  const covers = (list: readonly Unit[], at: { start: number; end: number }, kept: (unit: Unit) => boolean) =>
    list.slice(at.start + 1, at.end).some((unit) => !unit.marker && kept(unit));
  const collapsed = new Set<string>();
  for (const cid of new Set(was.flatMap((unit) => (unit.marker && unit.commentId ? [unit.commentId] : [])))) {
    const wasRange = range(was, cid);
    const nowRange = range(now, cid);
    if (!wasRange || !nowRange) continue;
    if (covers(was, wasRange, (unit) => unit.status === 'fixed' || unit.status === 'optional' || unit.status === 'own')
      && !covers(now, nowRange, () => true)) collapsed.add(cid);
  }
  if (collapsed.size === 0) return false;
  const others = (list: readonly Unit[]) => list.filter((unit) => !unit.marker || !collapsed.has(unit.commentId ?? ''));
  if (!matchProjected(others(was), others(now))) return false;
  for (const cid of collapsed) {
    const only = (list: readonly Unit[]) => list.filter((unit) => !unit.marker || unit.commentId === cid);
    if (!matchProjected(only(was), only(now))) return false;
  }
  return true;
}

/** A foreign comment marker that stands in a paragraph with another w14:paraId than before (both sides have one). */
function markerMovedToAnotherParagraph(before: readonly ForeignElement[], after: readonly ForeignElement[], dropComments: boolean, resolved: readonly ForeignChangeKey[] = []): string | null {
  if (dropComments) return null;
  const key = (element: ForeignElement) => `${element.part}\0${canonicalForeignXmlIn(element.outerXml, element.namespaces)}`;
  const afterParagraphs = new Map<string, Set<string | undefined>>();
  for (const element of after) {
    if (element.kind !== 'comment-marker') continue;
    const set = afterParagraphs.get(key(element)) ?? new Set();
    set.add(element.markerPosition?.paraId);
    afterParagraphs.set(key(element), set);
  }
  for (const element of before) {
    const paraId = element.markerPosition?.paraId;
    if (element.kind !== 'comment-marker' || !paraId) continue;
    // The mark of its paragraph (or the preceding paragraph in the same container) is a change this action resolves:
    // the two paragraphs may join, keeping either paraId. The range checks place the marker.
    const markChange = element.markerPosition?.markChange;
    const prevMarkChange = element.markerPosition?.prevMarkChange;
    if ((markChange && resolved.some((key) => keyMatches(markChange.key, key))) ||
      (prevMarkChange && resolved.some((key) => keyMatches(prevMarkChange.key, key)))) continue;
    const now = afterParagraphs.get(key(element));
    if (now && !now.has(paraId) && ![...now].includes(undefined)) return foreignInvariantSentence(element.author, element.place);
  }
  return null;
}

function compareBags(
  before: readonly ForeignElement[],
  after: readonly ForeignElement[],
  resolved: readonly ForeignChangeKey[],
  options: { dropComments?: boolean; allowAddedCopies?: boolean; canonical?: boolean; edit?: OperationEdit },
  view: View,
): string | null {
  const dropComments = options.dropComments === true;
  const operation = options.edit;
  const left = elementBag(before, resolved, dropComments, options.canonical, view, operation && { operation, side: 'before' });
  const right = elementBag(after, resolved, dropComments, options.canonical, view, operation && { operation, side: 'after' });
  for (const key of [...left.keys()].sort()) {
    const beforeCount = left.get(key)!.count;
    const afterCount = right.get(key)?.count ?? 0;
    const same = options.allowAddedCopies ? afterCount >= beforeCount : afterCount === beforeCount;
    if (same) continue;
    const { author, unrecordedAuthor, conflictingAuthors, place } = left.get(key)!.sample;
    if (conflictingAuthors) return `nie zastosowano: ta operacja zmieniłaby element ze sprzecznymi wartościami w atrybutach autora w miejscu ${place}.`;
    return foreignInvariantSentence(unrecordedAuthor ? '' : author, place);
  }
  return null;
}

export async function readForeignPackageParts(bytes: Uint8Array | Buffer): Promise<Map<string, string>> {
  const pkg = await readZipPackage(bytes);
  const parts = new Map<string, string>();
  for (const name of pkg.paths()) {
    if (!foreignPart.test(name)) continue;
    const xml = await pkg.xmlText(name);
    if (xml !== undefined) parts.set(name, xml);
  }
  return parts;
}

/**
 * R5b-C: whether a marker of a foreign comment stands inside the own insertion `revisionId` or right at it (only own
 * insertions or deleted text between). Rewriting such an insertion would change what the comment covers.
 */
export function foreignBoundaryAtOwnInsertion(elements: readonly ForeignElement[], part: string, revisionId: string): boolean {
  const touches = (nodes: readonly RangeNode[], fromEnd: boolean): boolean => {
    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[fromEnd ? nodes.length - 1 - i : i];
      if (node.length === 0) continue;
      if (!node.ins?.own) {
        if (node.del) continue;
        return false;
      }
      if (node.ins.key.revisionId === revisionId) return true;
    }
    return false;
  };
  return elements.some((element) => element.kind === 'comment-marker' && element.part === part && element.markerPosition &&
    (touches(element.markerPosition.before, true) || touches(element.markerPosition.after ?? [], false)));
}

export interface RetainedCommentNotice {
  id: string;
  author: string;
  place: string;
  collapsed: boolean;
}

const INLINE_RANGE_CONTENT = /^w:(?:tab|br|cr|noBreakHyphen|softHyphen|sym|drawing|pict|object|footnoteReference|endnoteReference)$/;

function commentRangeStats(xml: string): Map<string, { len: number; startOffset: number; hasStart: boolean; hasEnd: boolean }> {
  const stats = new Map<string, { len: number; startOffset: number; hasStart: boolean; hasEnd: boolean }>();
  if (!xml.includes('commentRangeStart')) return stats;
  const active = new Set<string>();
  const ensure = (id: string) => {
    let row = stats.get(id);
    if (!row) {
      row = { len: 0, startOffset: -1, hasStart: false, hasEnd: false };
      stats.set(id, row);
    }
    return row;
  };
  const visit = (element: XmlElementSpan, parent: string): void => {
    if (element.name === 'mc:Fallback' || element.name.endsWith(':Fallback')) return;
    if (element.name === 'w:commentRangeStart') {
      const id = xmlAttribute(xml.slice(element.start, element.openEnd), 'w:id');
      if (id !== undefined) {
        const row = ensure(id);
        row.hasStart = true;
        if (row.startOffset < 0) row.startOffset = element.start;
        active.add(id);
      }
      return;
    }
    if (element.name === 'w:commentRangeEnd') {
      const id = xmlAttribute(xml.slice(element.start, element.openEnd), 'w:id');
      if (id !== undefined) {
        ensure(id).hasEnd = true;
        active.delete(id);
      }
      return;
    }
    if (active.size > 0) {
      if (element.name === 'w:t' || element.name === 'w:delText') {
        const text = unescapeXml(xml.slice(element.openEnd, element.closeStart).replace(/<[^>]*>/g, ''));
        if (text.length > 0) for (const id of active) ensure(id).len += text.length;
        return;
      }
      if (parent === 'w:r' && INLINE_RANGE_CONTENT.test(element.name)) {
        for (const id of active) ensure(id).len += 1;
        return;
      }
    }
    for (const child of element.children) visit(child, element.name);
  };
  for (const root of indexXmlElements(xml)) visit(root, '');
  return stats;
}

/**
 * D15: comments of other authors (`!ownAuthors.has(author)`) that survived a decision (accept deletion / reject
 * insertion) after all of their anchored text was removed (range collapsed to a point at the place of removed text).
 * Returns each such comment in document order with its author and post-decision place.
 */
export async function retainedCommentsAfterTextRemoval(
  before: Uint8Array,
  after: Uint8Array,
  ownAuthors: ReadonlySet<string> = new Set(),
): Promise<RetainedCommentNotice[]> {
  const [beforePkg, afterPkg] = await Promise.all([readZipPackage(before), readZipPackage(after)]);
  const commentsXml = await afterPkg.xmlText('word/comments.xml');
  if (commentsXml === undefined) return [];
  const authors = new Map<string, string>();
  for (const match of commentsXml.matchAll(/<w:comment\b[^>]*>/g)) {
    const id = xmlAttribute(match[0], 'w:id');
    const rawAuthor = (xmlAttribute(match[0], 'w:author') ?? '').trim();
    if (id !== undefined && !ownAuthors.has(rawAuthor)) {
      authors.set(id, rawAuthor || 'autor nieznany');
    }
  }
  if (authors.size === 0) return [];

  const retained: RetainedCommentNotice[] = [];
  for (const name of afterPkg.paths()) {
    if (!foreignPart.test(name) || /\/comments/i.test(name)) continue;
    const afterXml = await afterPkg.xmlText(name);
    if (!afterXml || !afterXml.includes('commentRangeStart')) continue;
    const beforeXml = await beforePkg.xmlText(name);
    if (beforeXml === undefined) continue;
    const beforeStats = commentRangeStats(beforeXml);
    const afterStats = commentRangeStats(afterXml);
    const places = name === 'word/document.xml' ? documentParagraphPlaces(afterXml) : [];
    for (const [id, afterRow] of afterStats) {
      const beforeRow = beforeStats.get(id);
      if (!beforeRow?.hasStart || !beforeRow.hasEnd || !afterRow.hasStart || !afterRow.hasEnd) continue;
      if (beforeRow.len <= 0 || afterRow.len !== 0) continue;
      const author = authors.get(id);
      if (!author) continue;
      retained.push({
        id,
        author,
        place: placeAt(name, afterRow.startOffset, places),
        collapsed: true,
      });
    }
  }
  return retained;
}
