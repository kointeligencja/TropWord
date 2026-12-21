import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { assistantExportNameMessage, isAssistantName, normaliseAuthorName } from './author-name';
import { isWordCraftApplication, isWordCraftDefaultAuthor } from './author-aliases';
import { cdataAsText, declaredAsUtf8, decodeTextContent, decodeXmlBytes, escapeXml, unescapeXml } from './xml-text';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { folioNamespacePrefix, stripFolioMarkup } from './folio-markup';
import { dropAssistantPeople, dropPeopleOf } from './assistant-people';
import { assertCanonicalNamespaces } from './namespace-check';
import { assistantDurableIds } from './assistant-comments';
import { assertNoCommentRemnants, assertNoNewDanglingRelationships, findCommentParts, isCommentRelationshipType, resolveTarget } from './comment-parts';
import { xmlPartNames } from './xml-parts';
import { readZipPackage, type ReadOnlyZip } from './zip-cache';
import { equalBytes } from './bytes';
import {
  deriveInitials,
  isAuthorlessProtectedElement,
  readRevisionAuthor,
  readRevisionAuthorship,
  revisionAuthorAttributes,
  revisionAuthorIssue,
  xmlAttributePattern,
} from './revision-authors';
import {
  applyXmlEdits,
  bodyPartName,
  cleanDelete,
  cleanUnwrap,
  commentPart,
  customXmlRangeName,
  describeRevisionOwner,
  escapeRegex,
  getAttr,
  indexStoryChanges,
  packagePlace,
  protectsForeignSubtree,
  repairParagraphContainers,
  storyPartName,
  structureBlockMessage,
  structureChangeLabel,
  unpairedMoveBlockMessage,
  unpairedMoveStarts,
  wordXmlPart,
  type XmlEdit,
} from './ooxml-structure';
import type { ExportMode, LeakPositionClass, ZipLeakAudit } from './types';

/**
 * Export layer: everything that works on the BYTES of a .docx package, whichever code produced
 * them. The folio session serialises its working copy to bytes; from there on only these functions run: the clean-export cleaner
 * (cleanDocxParts), the assistant-to-lawyer author remap with rsid stripping
 * (remapAssistantAuthorInDocxZip), the leak scan (scanDocxZipForLeaks) and the lists of what
 * blocks each export (clientExportBlockerListsFromBytes).
 */

/**
 * Formats a timestamp to minute precision (YYYY-MM-DDTHH:MM:00Z) per PRD review pkt 2.
 */
export function roundDateToMinuteIso(date: Date = new Date()): string {
  const d = new Date(date.getTime());
  d.setUTCSeconds(0, 0);
  return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

function countOccurrences(content: string, token: string): number {
  let count = 0;
  let offset = 0;
  while ((offset = content.indexOf(token, offset)) !== -1) {
    count += 1;
    offset += token.length;
  }
  return count;
}

const identityAttribute = /^(?:[^:]+:)?(?:author|initials|userId)$/;
// A cheap pre-filter for parts that can hold an identity attribute at all.
export const identityAttributeHint = /author|initials|userId/;

// Folded like the export name check, so an invisible variant of the assistant name is the assistant too.
function isAssistantIdentity(value: string, assistant: string): boolean {
  return normaliseAuthorName(unescapeXml(value)) === assistant;
}

function emptyLeakCounts(): Record<LeakPositionClass, number> {
  return { author: 0, style: 0, text: 0, metadata: 0, tool: 0 };
}

function paragraphLeakText(xml: string, paragraph: XmlElementSpan): { visible: string; deleted: string } {
  let visible = '';
  let deleted = '';
  const walk = (element: XmlElementSpan) => {
    if (element !== paragraph && element.name === 'w:p') return;
    if (element.name === 'w:t') visible += unescapeXml(xml.slice(element.openEnd, element.closeStart));
    else if (element.name === 'w:delText') deleted += unescapeXml(xml.slice(element.openEnd, element.closeStart));
    else element.children.forEach(walk);
  };
  walk(paragraph);
  return { visible, deleted };
}

function attributeValueRange(open: string, openStart: number, name: string): [number, number] | undefined {
  const match = new RegExp(`\\b${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*(["'])([\\s\\S]*?)\\1`).exec(open);
  if (!match) return undefined;
  const valueStart = openStart + match.index + match[0].length - match[2].length - 1;
  return [valueStart, valueStart + match[2].length];
}

interface ParsedXmlLeakSource {
  xml: string;
  lowerXml: string;
  hasIdentityHint: boolean;
  hasParagraph: boolean;
  hasEntitiesOrCdata: boolean;
  roots?: XmlElementSpan[];
}

function prepareXmlLeakSource(xml: string): ParsedXmlLeakSource {
  return {
    xml,
    lowerXml: xml.toLowerCase(),
    hasIdentityHint: identityAttributeHint.test(xml),
    hasParagraph: xml.includes('<w:p'),
    hasEntitiesOrCdata: xml.includes('&') || xml.includes('<![CDATA['),
  };
}

function countXmlLeakPositions(source: string | ParsedXmlLeakSource, token: string, assistant: string) {
  const prepared = typeof source === 'string' ? prepareXmlLeakSource(source) : source;
  const { xml, lowerXml, hasIdentityHint, hasParagraph, hasEntitiesOrCdata } = prepared;
  if (!(token === assistant && hasIdentityHint) && !hasParagraph && !hasEntitiesOrCdata && !lowerXml.includes(token)) {
    return { counts: emptyLeakCounts(), assistantIdentities: 0 };
  }
  let assistantIdentities = 0;
  const counts = emptyLeakCounts();
  const masked: Array<[number, number]> = [];
  const take = (kind: LeakPositionClass, value: string | undefined) => {
    if (!value) return;
    counts[kind] += countOccurrences(value.toLowerCase(), token);
  };
  const blank = (range: [number, number] | undefined) => {
    if (range && range[1] > range[0]) masked.push(range);
  };
  const paragraphs: XmlElementSpan[] = [];
  const collectParagraphs = (element: XmlElementSpan) => {
    if (element.name === 'w:p') paragraphs.push(element);
    element.children.forEach(collectParagraphs);
  };
  const roots = prepared.roots ??= indexXmlElements(xml);
  roots.forEach(collectParagraphs);
  // A text element counts as text of the document when a paragraph encloses it (R4: tracked by depth, not searched per element).
  const visit = (element: XmlElementSpan, insideParagraph = false) => {
    const open = xml.slice(element.start, element.openEnd);
    if (hasIdentityHint) {
      for (const match of open.matchAll(xmlAttributePattern)) {
        const [, name, equals, , value] = match;
        if (!identityAttribute.test(name)) continue;
        const start = element.start + match.index + name.length + equals.length + 1;
        take('author', unescapeXml(value));
        blank([start, start + value.length]);
        if (token === assistant && isAssistantIdentity(value, assistant)) assistantIdentities += 1;
      }
    }
    if (element.name === 'dc:creator' || element.name === 'cp:lastModifiedBy' || element.name === 'lastModifiedBy') {
      // R4e: the text as the parser reads it (CDATA, entities, character references), not the raw markup.
      const creator = decodeTextContent(xml.slice(element.openEnd, element.closeStart));
      take('author', creator);
      blank([element.openEnd, element.closeStart]);
    }
    if (element.name === 'w:style') {
      take('style', getAttr(open, 'w:styleId'));
      blank(attributeValueRange(open, element.start, 'w:styleId'));
      for (const child of element.children) {
        if (child.name !== 'w:name') continue;
        const nameOpen = xml.slice(child.start, child.openEnd);
        take('style', getAttr(nameOpen, 'w:val'));
        blank(attributeValueRange(nameOpen, child.start, 'w:val'));
      }
    }
    if (element.name === 'w:t' || element.name === 'w:delText') {
      blank([element.openEnd, element.closeStart]);
      if (!insideParagraph) take('text', unescapeXml(xml.slice(element.openEnd, element.closeStart)));
    }
    element.children.forEach((child) => visit(child, insideParagraph || element.name === 'w:p'));
  };
  roots.forEach((root) => visit(root));
  for (const paragraph of paragraphs) {
    const { visible, deleted } = paragraphLeakText(xml, paragraph);
    const visibleCount = countOccurrences(visible.toLowerCase(), token);
    const deletedCount = countOccurrences(deleted.toLowerCase(), token);
    // A tracked edit repeats the original token in w:delText and w:t. That pair is
    // still one text occurrence. Both copies are text, so neither becomes metadata.
    counts.text += Math.max(visibleCount, deletedCount);
  }
  const hidden = masked.sort((left, right) => left[0] - right[0]);
  let cursor = 0;
  const maskedChunks: string[] = [];
  for (const [start, end] of hidden) {
    if (start < cursor) continue;
    maskedChunks.push(xml.slice(cursor, start), ' '.repeat(end - start));
    cursor = end;
  }
  maskedChunks.push(xml.slice(cursor));
  counts.metadata = countOccurrences(unescapeXml(maskedChunks.join('')).toLowerCase(), token);
  return { counts, assistantIdentities };
}

interface PreparedPartLeakData {
  isXml: boolean;
  xml?: ParsedXmlLeakSource;
  utf8Lower?: string;
  latin1Lower?: string;
}

const leakUtf8Decoder = new TextDecoder();

async function preparePartLeakData(pkg: ReadOnlyZip, name: string, preloadedBytes?: Uint8Array): Promise<PreparedPartLeakData> {
  const bytes = preloadedBytes ?? (await pkg.bytes(name))!;
  if (/\.(xml|rels)$/i.test(name)) {
    return { isXml: true, xml: prepareXmlLeakSource(decodeXmlBytes(bytes, false)) };
  }
  return {
    isXml: false,
    utf8Lower: leakUtf8Decoder.decode(bytes).toLowerCase(),
    latin1Lower: Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('latin1').toLowerCase(),
  };
}

function countPreparedPartLeakPositions(data: PreparedPartLeakData, token: string, assistant: string) {
  if (data.isXml && data.xml) return countXmlLeakPositions(data.xml, token, assistant);
  const counts = emptyLeakCounts();
  counts.metadata = Math.max(
    countOccurrences(data.utf8Lower ?? '', token),
    countOccurrences(data.latin1Lower ?? '', token),
  );
  return { counts, assistantIdentities: 0 };
}

// The opened original never changes during a session, and every trial export and every export compares with it, so what
// the scan counts in it is kept per original (the hub passes the same bytes each time) and per part, token and name.
const baselineCounts = new WeakMap<object, Map<string, Record<LeakPositionClass, number>>>();

async function baselineLeakCounts(
  original: Uint8Array | ArrayBuffer | Buffer | undefined,
  baselinePkg: ReadOnlyZip,
  name: string,
  token: string,
  assistant: string,
  preparedBaseline: { data?: PreparedPartLeakData },
): Promise<Record<LeakPositionClass, number>> {
  const key = `${name}\u0000${token}\u0000${assistant}`;
  const kept = original && typeof original === 'object' ? baselineCounts.get(original) : undefined;
  const found = kept?.get(key);
  if (found) return found;
  const data = preparedBaseline.data ??= await preparePartLeakData(baselinePkg, name);
  const counts = countPreparedPartLeakPositions(data, token, assistant).counts;
  if (original && typeof original === 'object') {
    const map = kept ?? new Map<string, Record<LeakPositionClass, number>>();
    map.set(key, counts);
    if (!kept) baselineCounts.set(original, map);
  }
  return counts;
}

/** The classes of position that stop an export: who made it (identity), data about the file and traces of the tool. */
const blockingLeakClasses: ReadonlySet<LeakPositionClass> = new Set<LeakPositionClass>(['author', 'metadata', 'tool']);

/** Scan every output part and compare candidates against the same part in the opened original. */
export async function scanDocxZipForLeaks(
  docxBuffer: Uint8Array | ArrayBuffer | Buffer,
  forbiddenTokens: string[],
  originalZipBytes?: Uint8Array | ArrayBuffer | Buffer,
  assistantAuthor = 'Asystent'
): Promise<ZipLeakAudit> {
  const pkg = await readZipPackage(docxBuffer);
  const original = originalZipBytes && await readZipPackage(originalZipBytes);
  const tokens = forbiddenTokens.map((t) => t.trim()).filter((t) => t.length >= 3);
  const leaks: ZipLeakAudit['leaks'] = [];
  const reported: ZipLeakAudit['leaks'] = [];
  const positionClasses: LeakPositionClass[] = ['author', 'style', 'text', 'metadata'];
  const assistant = assistantAuthor.toLowerCase();
  let scannedFiles = 0;

  for (const name of pkg.paths()) {
    scannedFiles += 1;
    const isXmlPart = /\.(xml|rels)$/i.test(name);
    const hasBaseline = Boolean(original?.has(name));
    let outputBytes: Uint8Array | undefined;
    // Binary entries never carry assistantIdentities or folio tool traces; when byte-identical to the original,
    // exportCount === originalCount for every token so addedOccurrences is provably 0.
    if (!isXmlPart && hasBaseline && original) {
      outputBytes = await pkg.bytes(name);
      const baselineBytes = await original.bytes(name);
      if (outputBytes && baselineBytes && equalBytes(outputBytes, baselineBytes)) {
        continue;
      }
    }
    const preparedOutput = await preparePartLeakData(pkg, name, outputBytes);
    const preparedBaseline: { data?: PreparedPartLeakData } = {};
    for (const pattern of tokens) {
      const token = pattern.toLowerCase();
      const output = countPreparedPartLeakPositions(preparedOutput, token, assistant);
      const baseline = hasBaseline && original
        ? await baselineLeakCounts(originalZipBytes, original, name, token, assistant, preparedBaseline)
        : emptyLeakCounts();
      for (const positionClass of positionClasses) {
        const exportCount = output.counts[positionClass];
        const originalCount = baseline[positionClass];
        const addedOccurrences = Math.max(exportCount - originalCount, 0);
        const forbiddenOccurrences = positionClass === 'author' ? output.assistantIdentities : 0;
        if (addedOccurrences || forbiddenOccurrences) {
          // Owner decision 5 (R4): only identity and metadata block; a word in the text or in a style name is reported.
          (blockingLeakClasses.has(positionClass) ? leaks : reported).push({
            file: name,
            pattern,
            addedOccurrences,
            forbiddenOccurrences,
            positionClass,
            exportCount,
            originalCount,
          });
        }
      }
    }
    // A trace of the editing tool is never part of a file that leaves the office, whatever the original held.
    if (preparedOutput.isXml && preparedOutput.xml) {
      const text = preparedOutput.xml.xml;
      // The URI may be written with character references (`urn:stella:&#102;olio`); the scan reads what the parser reads.
      if (preparedOutput.xml.hasEntitiesOrCdata || preparedOutput.xml.lowerXml.includes(folioNamespacePrefix)) {
        const count = countOccurrences(unescapeXml(text).toLowerCase(), folioNamespacePrefix);
        if (count > 0) {
          leaks.push({ file: name, pattern: folioNamespacePrefix, addedOccurrences: count, forbiddenOccurrences: 0, positionClass: 'tool', exportCount: count, originalCount: 0 });
        }
      }
    }
  }

  return { passed: leaks.length === 0, scannedFiles, leaks, reported };
}

// Keep other authors' revisions and comments intact, including their internal rsid attributes.
function stripExportRsids(
  xml: string,
  fromAuthor: string,
  partName: string,
  ownAuthors: ReadonlySet<string> = new Set([fromAuthor]),
  preparsedRoots?: XmlElementSpan[],
) {
  const lowerPart = partName.toLowerCase();
  const isSettings = lowerPart === 'word/settings.xml';
  const isStyles = lowerPart === 'word/styles.xml';
  if (!isSettings && !xml.includes('rsid')) return { xml, count: 0 };
  const edits: Array<{ start: number; end: number; replacement: string }> = [];
  let count = 0;

  // keep: inside the lawyer's own revision, whose rsids stay as in main; only an assistant
  // change nested in it (and that change's content) is stripped.
  function visit(element: XmlElementSpan, keep = false): void {
    const { name, start, openEnd, end } = element;
    const open = xml.slice(start, openEnd);
    // Any element of another author stays byte-identical, including *PrChange,
    // customXml range starts, move range starts, comments, and their descendants.
    // A revision or comment with no author is treated the same way.
    if (protectsForeignSubtree(name, open, fromAuthor, ownAuthors)) return;
    const author = readRevisionAuthor(open);
    const keepHere = author === undefined ? keep : author !== fromAuthor;
    if (isSettings && name === 'w:rsids') {
      edits.push({ start, end, replacement: '' });
      count += 1;
      return;
    }
    if (isStyles && !keepHere && name === 'w:rsid') {
      edits.push({ start, end, replacement: '' });
      count += 1;
      return;
    }
    const updated = keepHere ? open : open.replace(/\s+w:rsid[A-Za-z0-9]*\s*=\s*(?:"[^"]*"|'[^']*')/g, () => {
      count += 1;
      return '';
    });
    if (updated !== open) edits.push({ start, end: openEnd, replacement: updated });
    element.children.forEach((child) => visit(child, keepHere));
  }
  (preparsedRoots ?? indexXmlElements(xml)).forEach((element) => visit(element));

  if (edits.length === 0) return { xml, count: 0 };
  let cursor = 0;
  const fragments: string[] = [];
  for (const { start, end, replacement } of edits) {
    fragments.push(xml.slice(cursor, start), replacement);
    cursor = end;
  }
  fragments.push(xml.slice(cursor));
  return { xml: fragments.join(''), count };
}

const remappableAuthorElement = /^w(?:15|16cid|16cex)?:(?:customXml(?:Ins|Del|MoveFrom|MoveTo)RangeStart|move(?:From|To)RangeStart|ins|del|rPrChange|pPrChange|tblPrChange|tblPrExChange|tblGridChange|trPrChange|tcPrChange|sectPrChange|cellIns|cellDel|cellMerge|numberingChange|moveFrom|moveTo|comment|commentEx|commentId)$/;

interface ClientExportAuthorIssue {
  message: string;
  /** False when the clean export removes the offending element (comment parts, own deletions). */
  blocksClean: boolean;
}

function clientExportAuthorIssues(
  xml: string,
  part: string,
  roots: XmlElementSpan[],
  fromAuthor: string,
  ownAuthors: ReadonlySet<string> = new Set([fromAuthor]),
  // Also list own-element identities that the export leaves in place; off only for the
  // pre-clean check, whose output is checked again before the remap.
  unreplaced = true,
  firstOnly = false,
  // Own content-control markers (as `start:end` offsets) that cleanDocxParts removes.
  removedMarkers: ReadonlySet<string> = new Set(),
): ClientExportAuthorIssue[] {
  const assistant = fromAuthor.toLowerCase();
  // Mirrors remapWordAuthorAttributes: the only assistant identities the export replaces.
  const lowerPart = part.toLowerCase();
  const isPeople = lowerPart === 'word/people.xml';
  const isComments = lowerPart.includes('comments');
  const removedByClean = commentPart.test(part);
  const replacedByExport = (name: string, open: string, key: string, value: string) => {
    if (isPeople && key === 'w15:userId' && unescapeXml(value) === fromAuthor) return true;
    const remapAuthor = (remappableAuthorElement.test(name) || isPeople || isComments) && readRevisionAuthor(open) === fromAuthor;
    return remapAuthor && (revisionAuthorAttributes.has(key) || key === 'w:initials');
  };
  const issues: ClientExportAuthorIssue[] = [];
  // foreignOnly: an own identity above was already reported, so only a foreign element below,
  // which the export checks wherever it sits, adds an issue.
  function inspect(elements: XmlElementSpan[], foreignAncestor: boolean, ownDeletion: boolean, foreignOnly = false): boolean {
    for (const { name, start, openEnd, end, children } of elements) {
      const open = xml.slice(start, openEnd);
      const { author, conflicting } = readRevisionAuthorship(open);
      if (conflicting) {
        issues.push({ message: `Eksport dla klienta jest zablokowany. Element ${name} w części pakietu ${part} ma sprzeczne wartości w atrybutach autora.`, blocksClean: true });
        if (firstOnly) return true;
        continue;
      }
      // The configured lawyer's own revisions are not another author's: an assistant
      // change inside them may be remapped or cleaned like any other own change.
      const foreign = foreignAncestor ||
        (author !== undefined ? author !== fromAuthor && !ownAuthors.has(author) : isAuthorlessProtectedElement(name));
      // Mirrors cleanDocxParts: it drops these elements with everything inside, or unwraps
      // them, so an identity on their own tag never reaches .final.docx.
      const commentReferenceRun = name === 'w:r' && children.some((child) => child.name === 'w:commentReference') &&
        children.every((child) => child.name === 'w:commentReference' || child.name === 'w:rPr');
      const deletedWithContent = cleanDelete.has(name) || commentMarkup.test(name) || commentReferenceRun;
      const deleted = ownDeletion || (!foreign && deletedWithContent);
      const tagRemoved = !foreign && (deletedWithContent || cleanUnwrap.has(name) || removedMarkers.has(`${start}:${end}`));
      if (foreign || unreplaced) {
        const identity = [...open.matchAll(xmlAttributePattern)].find(([, key, , , value]) =>
          identityAttribute.test(key) && isAssistantIdentity(value, assistant) &&
          (foreign || !replacedByExport(name, open, key, value)));
        if (identity && (foreign || !foreignOnly)) {
          issues.push(foreign
            ? { message: `Eksport dla klienta jest zablokowany. W części pakietu ${part} atrybut ${identity[1]} elementu ${name} zawiera tożsamość „${fromAuthor}” w obrębie elementu innego autora lub elementu bez zapisanego autora.`, blocksClean: true }
            : { message: `Eksport dla klienta jest zablokowany. W części pakietu ${part} atrybut ${identity[1]} elementu ${name} zawiera tożsamość „${fromAuthor}”, której TropWord nie zamienia przy eksporcie.`, blocksClean: !removedByClean && !deleted && !tagRemoved });
          if (firstOnly) return true;
          // Everything below a foreign element is foreign and already blocks.
          if (foreign) continue;
          // Children of an own element are looked at too: a foreign one below counts even
          // when this element is deleted, because the export checks it before deleting.
          if (inspect(children, foreign, deleted, foreignOnly || !tagRemoved)) return true;
          continue;
        }
      }
      if (inspect(children, foreign, deleted, foreignOnly)) return true;
    }
    return false;
  }
  inspect(roots, false, false);
  return issues;
}

/**
 * Assistant identities in a part outside word/*.xml. scanDocxZipForLeaks counts an identity
 * attribute (author, initials, userId) that folds to the assistant name in every xml and rels
 * part of the output, whatever the original held. The export replaces none of them except the
 * literal assistant name anywhere in customXml/, so the rest is listed here, with the same
 * part scope and the same predicate (identityAttribute and isAssistantIdentity) as the scan.
 */
function packageIdentityBlockers(xml: string, part: string, fromAuthor: string, firstOnly = false): string[] {
  if (!identityAttributeHint.test(xml)) return [];
  const assistant = fromAuthor.toLowerCase();
  const replacesLiteral = part.toLowerCase().startsWith('customxml/');
  const escapedFrom = escapeXml(fromAuthor);
  const blockers: string[] = [];
  const visit = (element: XmlElementSpan): boolean => {
    const open = xml.slice(element.start, element.openEnd);
    for (const [, key, , , value] of open.matchAll(xmlAttributePattern)) {
      if (!identityAttribute.test(key) || !isAssistantIdentity(value, assistant)) continue;
      if (replacesLiteral && value.includes(escapedFrom)) continue;
      blockers.push(`Eksport dla klienta jest zablokowany. W części pakietu ${part} atrybut ${key} elementu ${element.name} zawiera tożsamość „${fromAuthor}” (także w zapisie z innymi wielkimi literami, znakami niewidocznymi lub kodami znaków), której TropWord nie zamienia przy eksporcie.`);
      if (firstOnly) return true;
    }
    return element.children.some(visit);
  };
  indexXmlElements(xml).some(visit);
  return blockers;
}

function assertConsistentExportAuthors(
  xml: string,
  part: string,
  roots: XmlElementSpan[],
  fromAuthor: string,
  ownAuthors?: ReadonlySet<string>,
  unreplaced = true,
): void {
  const [issue] = clientExportAuthorIssues(xml, part, roots, fromAuthor, ownAuthors, unreplaced, true);
  if (issue) throw new Error(issue.message);
}


const dateUtcAttribute = /^w16(?:du|cex):dateUtc$/;

function remapWordAuthorAttributes(
  xml: string,
  part: string,
  fromAuthor: string,
  escapedTo: string,
  newInitials: string,
  newDate: string,
  ownAuthors: ReadonlySet<string> = new Set([fromAuthor]),
  role?: 'comments' | 'people' | 'extensible',
  assistantDurable: ReadonlySet<string> = new Set(),
  remapAliases: ReadonlySet<string> = new Set(),
  preparsedRoots?: XmlElementSpan[],
): { xml: string; authorRemappedCount: number; revisionDateUpdatedCount: number } {
  const isPeople = part === 'word/people.xml' || role === 'people';
  const isComments = part.includes('comments') || role === 'comments' || role === 'extensible';
  if (!isPeople && !isComments && !xml.includes('author')) {
    return { xml, authorRemappedCount: 0, revisionDateUpdatedCount: 0 };
  }
  const edits: XmlEdit[] = [];
  let authorRemappedCount = 0;
  let revisionDateUpdatedCount = 0;
  const roots = preparsedRoots ?? indexXmlElements(xml);
  const targetNormalised = normaliseAuthorName(unescapeXml(escapedTo));
  // If people.xml already contains a person record for toAuthor (or we already kept one remapped record),
  // drop duplicate remapped-alias person records instead of duplicating the lawyer in people.xml.
  let hasTargetPerson = false;
  if (isPeople && remapAliases.size > 0) {
    const checkTarget = (el: XmlElementSpan) => {
      if (el.name === 'w15:person') {
        const a = readRevisionAuthor(xml.slice(el.start, el.openEnd));
        if (a !== undefined && normaliseAuthorName(a) === targetNormalised) hasTargetPerson = true;
      }
      el.children.forEach(checkTarget);
    };
    roots.forEach(checkTarget);
  }
  const visit = (element: XmlElementSpan, inRemappedPerson = false) => {
    const { name, start, openEnd, end } = element;
    const open = xml.slice(start, openEnd);
    if (protectsForeignSubtree(name, open, fromAuthor, ownAuthors)) return;
    const elementAuthor = readRevisionAuthor(open);
    const isFromAssistant = (remappableAuthorElement.test(name) || isPeople || isComments) &&
      elementAuthor === fromAuthor;
    const isFromAlias = (remappableAuthorElement.test(name) || isPeople || isComments) &&
      elementAuthor !== undefined && remapAliases.has(elementAuthor);
    const remapAuthor = isFromAssistant || isFromAlias;
    if (isPeople && name === 'w15:person' && isFromAlias) {
      if (hasTargetPerson) {
        edits.push({ span: { start, end }, replacement: '' });
        authorRemappedCount += 1;
        return;
      }
      hasTargetPerson = true;
    }
    // R4b / R-WC5: the account of the assistant's or confirmed alias's person record (userId, providerId) becomes the lawyer's name and no provider.
    const remappedPerson = inRemappedPerson || (isPeople && name === 'w15:person' && remapAuthor);
    if (remapAuthor || isPeople || isComments) {
      const updated = open.replace(xmlAttributePattern, (attribute, key: string, equals: string, quote: string, value: string) => {
        if (remapAuthor && key === 'w:initials') return `w:initials="${newInitials}"`;
        if (isFromAssistant && key === 'w:date') {
          if (!isPeople && !isComments && value !== newDate) revisionDateUpdatedCount += 1;
          return `w:date="${newDate}"`;
        }
        // R4e: the UTC date of the same revision or comment is the same rounded minute (the screen promises it).
        if (isFromAssistant && dateUtcAttribute.test(key)) return `${key}${equals}${quote}${newDate}${quote}`;
        // The extensible entry of a comment has no author of its own. It is the assistant's when its durableId leads (through
        // commentsIds) to a comment of the assistant: only then it gets the minute of w:date. A human comment keeps its seconds,
        // and an entry that cannot be linked is left as it is.
        if (role === 'extensible' && dateUtcAttribute.test(key) && assistantDurable.has(getAttr(open, 'w16cex:durableId') ?? '')) {
          return `${key}${equals}${quote}${newDate}${quote}`;
        }
        const auxiliaryAuthor = isPeople && key === 'w15:userId';
        if (isPeople && inRemappedPerson && name === 'w15:presenceInfo') {
          if (key === 'w15:userId' && value !== escapedTo) {
            authorRemappedCount += 1;
            return `${key}${equals}${quote}${escapedTo}${quote}`;
          }
          if (key === 'w15:providerId' && value !== 'None') return `${key}${equals}${quote}None${quote}`;
        }
        const unescaped = unescapeXml(value);
        if ((remapAuthor && revisionAuthorAttributes.has(key)) || (auxiliaryAuthor && (unescaped === fromAuthor || remapAliases.has(unescaped)))) {
          if (value !== escapedTo) authorRemappedCount += 1;
          return `${key}${equals}${quote}${escapedTo}${quote}`;
        }
        return attribute;
      });
      if (updated !== open) edits.push({ span: { start, end: openEnd }, replacement: updated });
    }
    element.children.forEach((child) => visit(child, remappedPerson));
  };
  roots.forEach((root) => visit(root));
  return {
    xml: edits.length ? applyXmlEdits(xml, edits) : xml,
    authorRemappedCount,
    revisionDateUpdatedCount,
  };
}

export async function remapAssistantAuthorInDocxZip(
  docxBuffer: Uint8Array | ArrayBuffer | Buffer,
  fromAuthor: string,
  toAuthor: string,
  options: {
    exportDateMinute?: string;
    forbiddenLeakTokens?: string[];
    originalZipBytes?: Uint8Array | ArrayBuffer | Buffer;
    /** Authors whose revisions are the lawyer's own besides fromAuthor; defaults to [toAuthor]. */
    ownAuthors?: ReadonlySet<string>;
    /** R-WC5 (additive): lawyer-confirmed author aliases to rewrite to toAuthor (revisions, comments, people.xml, docProps). */
    remapAliases?: readonly string[];
  } = {}
): Promise<{
  buffer: Uint8Array;
  exportDateMinute: string;
  authorRemappedCount: number;
  revisionDateUpdatedCount: number;
  rsidStrippedCount: number;
  assistantLeakCount: number;
  leakAudit: ZipLeakAudit;
}> {
  if (isAssistantName(toAuthor)) throw new Error(assistantExportNameMessage);
  const zip = await JSZip.loadAsync(docxBuffer);
  const escapedFrom = escapeXml(fromAuthor);
  const escapedTo = escapeXml(toAuthor);
  const newInitials = escapeXml(deriveInitials(toAuthor));
  const exportDateMinute = options.exportDateMinute || roundDateToMinuteIso();
  const escapedDate = escapeXml(exportDateMinute);
  const remapAliasSet = new Set(
    (options.remapAliases ?? []).filter((alias) => alias && alias !== fromAuthor && alias !== toAuthor),
  );
  const ownAuthors = new Set([fromAuthor, ...(options.ownAuthors ?? [toAuthor]), ...remapAliasSet]);

  let rsidStrippedCount = 0;
  let authorRemappedCount = 0;
  let revisionDateUpdatedCount = 0;

  const commentParts = await findCommentParts(zip);
  const assistantDurable = commentParts.extensible.length > 0
    ? await assistantDurableIds(docxBuffer, fromAuthor)
    : new Set<string>();
  const roleOf = (name: string): 'comments' | 'people' | 'extensible' | undefined =>
    commentParts.people.includes(name) ? 'people'
      : commentParts.extensible.includes(name) ? 'extensible'
        : [...commentParts.comments, ...commentParts.extended, ...commentParts.ids].includes(name) ? 'comments' : undefined;
  for (const name of await xmlPartNames(zip)) {
    const entry = zip.file(name);
    if (!entry || entry.dir) continue;

    let xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const originalXml = xml;
    const lower = name.toLowerCase();
    // R4e: a comment or people part is read as one whatever it is called.
    const role = roleOf(name);
    const isWordXml = wordXmlPart.test(name) || role !== undefined;
    let roots: XmlElementSpan[] | undefined;
    if (isWordXml) {
      if (identityAttributeHint.test(xml)) {
        roots = indexXmlElements(xml);
        assertConsistentExportAuthors(xml, name, roots, fromAuthor, ownAuthors);
      }
    } else {
      const [blocker] = packageIdentityBlockers(xml, name, fromAuthor, true);
      if (blocker) throw new Error(blocker);
    }

    const stripped = stripExportRsids(xml, fromAuthor, lower, ownAuthors, roots);
    xml = stripped.xml;
    rsidStrippedCount += stripped.count;
    if (stripped.count > 0) roots = undefined;

    if (lower === 'docprops/core.xml') {
      const edits: XmlEdit[] = [];
      let remappedCore = 0;
      const visit = (element: XmlElementSpan) => {
        if ((element.name === 'dc:creator' || element.name === 'cp:lastModifiedBy' || element.name === 'lastModifiedBy') && element.closeStart > element.openEnd) {
          const value = decodeTextContent(xml.slice(element.openEnd, element.closeStart));
          const trimmed = value.replace(/^[ \t\r\n]+/, '').replace(/[ \t\r\n]+$/, '');
          if (trimmed === fromAuthor || remapAliasSet.has(trimmed)) {
            edits.push({ span: { start: element.openEnd, end: element.closeStart }, replacement: escapedTo });
            remappedCore += 1;
          } else if (isWordCraftDefaultAuthor(trimmed)) {
            // R-WC5: never leak WordCraft User in docProps/core.xml (.klient.docx or .final.docx).
            const replacement = element.name === 'dc:creator' ? '' : escapedTo;
            edits.push({ span: { start: element.openEnd, end: element.closeStart }, replacement });
          }
        }
        element.children.forEach(visit);
      };
      indexXmlElements(xml).forEach(visit);
      if (edits.length) {
        xml = applyXmlEdits(xml, edits);
        authorRemappedCount += remappedCore;
      }
    } else if (/^docprops\/(app|custom)\.xml$/.test(lower)) {
      // R4e: a value is compared as the parser reads it (CDATA, entities, character references), not as raw markup.
      const isApp = lower === 'docprops/app.xml';
      const edits: XmlEdit[] = [];
      let remappedProps = 0;
      const visit = (element: XmlElementSpan) => {
        if (element.children.length === 0 && element.closeStart > element.openEnd) {
          const raw = xml.slice(element.openEnd, element.closeStart);
          const decoded = decodeTextContent(raw).replace(/^[ \t\r\n]+/, '').replace(/[ \t\r\n]+$/, '');
          const rawTrimmed = cdataAsText(raw).replace(/^[ \t\r\n]+/, '').replace(/[ \t\r\n]+$/, '');
          if (rawTrimmed === escapedFrom || remapAliasSet.has(decoded)) {
            const before = /^[ \t\r\n]*/.exec(raw)![0];
            const after = /[ \t\r\n]*$/.exec(raw)![0];
            edits.push({ span: { start: element.openEnd, end: element.closeStart }, replacement: before + escapedTo + after });
            remappedProps += 1;
          } else if (isApp && (element.name === 'Application' || element.name.endsWith(':Application')) && isWordCraftApplication(decoded)) {
            // R-WC5: scrub WordCraft tool name from docProps/app.xml Application in .klient.docx and .final.docx.
            edits.push({ span: { start: element.openEnd, end: element.closeStart }, replacement: '' });
          }
        }
        element.children.forEach(visit);
      };
      indexXmlElements(xml).forEach(visit);
      if (edits.length) {
        xml = applyXmlEdits(xml, edits);
        authorRemappedCount += remappedProps;
      }
    } else if (lower.startsWith('customxml/')) {
      xml = xml.replace(/<!\[CDATA\[([^]*?)\]\]>/g, (section, text: string) => (text.includes(fromAuthor) ? escapeXml(text) : section));
      xml = xml.replace(new RegExp(escapeRegex(escapedFrom), 'g'), () => {
        authorRemappedCount += 1;
        return escapedTo;
      });
    } else if (isWordXml) {
      const remapped = remapWordAuthorAttributes(xml, role === 'people' ? 'word/people.xml' : lower, fromAuthor, escapedTo, newInitials, escapedDate, ownAuthors, role, assistantDurable, remapAliasSet, roots);
      xml = remapped.xml;
      authorRemappedCount += remapped.authorRemappedCount;
      revisionDateUpdatedCount += remapped.revisionDateUpdatedCount;
    }

    if (xml !== originalXml) {
      zip.file(name, declaredAsUtf8(xml));
    }
  }

  const outBuffer = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

  const forbiddenTokens = Array.from(
    new Set([fromAuthor, ...(options.forbiddenLeakTokens ?? [])])
  );
  const leakAudit = await scanDocxZipForLeaks(outBuffer, forbiddenTokens, options.originalZipBytes, fromAuthor);
  const assistantLeakCount = leakAudit.leaks.filter((l) => l.pattern === fromAuthor).length;

  return {
    buffer: outBuffer,
    exportDateMinute,
    authorRemappedCount,
    revisionDateUpdatedCount,
    rsidStrippedCount,
    assistantLeakCount,
    leakAudit,
  };
}

const commentMarkup = /^w(?:15|16cid|16cex)?:(?:comment\w*)$/i;

/**
 * What cleanDocxParts does with one element of a part, the same rules for the clean export
 * and for the list of what blocks it: 'remove' drops the element and everything in it unread,
 * 'delete' drops it after its content was inspected, 'unwrap' keeps its content and loses its
 * own opening tag, undefined keeps it. Content-control range markers are decided elsewhere.
 */
type CleanElementFate = 'remove' | 'delete' | 'unwrap';

function cleanElementFate(part: string, element: XmlElementSpan, open: string, removedParts: ReadonlySet<string> = new Set()): CleanElementFate | undefined {
  const { name, children } = element;
  if (commentMarkup.test(name)) return 'remove';
  if (part.endsWith('.rels') && /(?:^|:)Relationship$/.test(name)) {
    // R4e: the exact types of the comment relationships (never a suffix of the type), and every relationship, of any
    // type, that points to a part the clean export removes.
    const target = getAttr(open, 'Target');
    if (isCommentRelationshipType(getAttr(open, 'Type') ?? '')) return 'remove';
    if (target && getAttr(open, 'TargetMode') !== 'External' && removedParts.has(resolveTarget(part, target))) return 'remove';
  }
  if (part === '[Content_Types].xml' && /(?:^|:)Override$/.test(name) &&
      (commentPart.test((getAttr(open, 'PartName') ?? '').replace(/^\//, '')) || removedParts.has((getAttr(open, 'PartName') ?? '').replace(/^\//, '')))) return 'remove';
  const commentReferenceRun = name === 'w:r' && children.some((child) => child.name === 'w:commentReference') &&
    children.every((child) => child.name === 'w:commentReference' || child.name === 'w:rPr');
  if (cleanDelete.has(name) || commentReferenceRun) return 'delete';
  if (cleanUnwrap.has(name)) return 'unwrap';
  return undefined;
}

export function unresolvedContentControlsMessage(partNames: Iterable<string>): string {
  const parts = [...new Set(partNames)].sort();
  const one = parts.length === 1;
  const partWord = one ? 'Część' : 'Części';
  const unresolvedWord = one ? 'tej zmiany' : 'tych zmian';
  const decisionWord = one ? 'tę zmianę' : 'te zmiany';
  const placeWord = one ? 'tej części' : 'tych częściach';
  return `Eksport czysty (.final.docx) jest zablokowany. Liczba części pakietu z nierozstrzygniętą zmianą kontrolki treści: ${parts.length}. ${partWord}: ${parts.join(', ')}. TropWord nie potrafi bezpiecznie rozstrzygnąć ${unresolvedWord} w ${placeWord} — otwórz plik w Wordzie, przyjmij lub odrzuć ${decisionWord} i wczytaj plik ponownie.`;
}

function containsCustomXmlRange(elements: XmlElementSpan[]): boolean {
  return elements.some((span) => customXmlRangeName.test(span.name) || containsCustomXmlRange(span.children));
}

/** What cleanDocxParts does with the content-control range markers of one part. */
function customXmlRangeCleanup(
  file: string,
  xml: string,
  roots: XmlElementSpan[],
  allowedAuthors: ReadonlySet<string> | undefined,
): { acceptable: Set<string>; explained: string[]; unresolved: boolean; foreign: boolean } {
  const result = { acceptable: new Set<string>(), explained: [] as string[], unresolved: false, foreign: false };
  if (!containsCustomXmlRange(roots)) return result;
  if (file !== bodyPartName && !storyPartName.test(file)) return { ...result, unresolved: true };
  for (const change of indexStoryChanges(file, { xml, dirty: false })) {
    if (!change.customXmlRange) continue;
    const message = change.summary.resolutionMessage;
    if (message) {
      if (message.includes('blokuje plik .final.docx')) result.explained.push(message);
      else result.unresolved = true;
      continue;
    }
    if (allowedAuthors && !allowedAuthors.has(change.summary.author)) {
      result.foreign = true;
      continue;
    }
    for (const marker of change.markers) result.acceptable.add(`${marker.start}:${marker.end}`);
  }
  return result;
}

function foreignPackageRevisionsMessage(parts: Iterable<string>): string {
  return `Eksport czysty (.final.docx) jest zablokowany. Wykryto otwarte zmiany innych autorów w częściach pakietu: ${[...parts].sort().join(', ')}.`;
}

/** Apply the same cleanup to snapshot analysis and to the XML written to the export. */
function cleanXmlPart(
  file: string,
  xml: string,
  roots: XmlElementSpan[],
  allowedAuthors: ReadonlySet<string> | undefined,
  nestedAuthors: ReadonlySet<string>,
  // R4c: comment parts found by the type of their relationship (a part may carry any name).
  removedParts: ReadonlySet<string> = new Set(),
): { xml: string | null; explained: string[]; unresolved: boolean; foreign: boolean } {
  if (commentPart.test(file) || removedParts.has(file)) return { xml: null, explained: [], unresolved: false, foreign: false };
  const isWordXml = wordXmlPart.test(file);
  const customRanges = customXmlRangeCleanup(file, xml, roots, allowedAuthors);
  const { explained, unresolved } = customRanges;
  let { foreign } = customRanges;
  if (isWordXml && unpairedMoveStarts(file, xml).size > 0) {
    const location = file === bodyPartName ? 'Treść główna' : packagePlace(file);
    explained.push(unpairedMoveBlockMessage(file, location));
  }

  function cleanRange(start: number, end: number, elements: XmlElementSpan[], insideDeletedRevision = false): string {
    const result: string[] = [];
    let cursor = start;
    for (const element of elements) {
      result.push(xml.slice(cursor, element.start), cleanElement(element, insideDeletedRevision));
      cursor = element.end;
    }
    result.push(xml.slice(cursor, end));
    return result.join('');
  }

  function cleanElement(element: XmlElementSpan, insideDeletedRevision: boolean): string {
    const { name, start, openEnd, closeStart, end, children } = element;
    const open = xml.slice(start, openEnd);
    if (customXmlRangeName.test(name)) {
      if (customRanges.acceptable.has(`${start}:${end}`)) return '';
      return open + cleanRange(openEnd, closeStart, children, insideDeletedRevision) + xml.slice(closeStart, end);
    }
    const authors = insideDeletedRevision ? nestedAuthors : allowedAuthors;
    const author = readRevisionAuthor(open);
    const protectedRevision = authors && (cleanUnwrap.has(name) || cleanDelete.has(name)) &&
      ((author !== undefined && !authors.has(author)) || (isAuthorlessProtectedElement(name) && revisionAuthorIssue(open)));
    const protectedTableChange = /^(?:w:tblPrChange|w:tblPrExChange|w:trPrChange|w:tcPrChange|w:tblGridChange)$/.test(name) &&
      (!author || !allowedAuthors?.has(author));
    if (protectedRevision || protectedTableChange) {
      if (isWordXml) foreign = true;
      else explained.push(`Eksport czysty (.final.docx) jest zablokowany. Część pakietu ${file} zawiera otwartą zmianę (${name}) ${describeRevisionOwner(open)}.`);
    }
    const structure = structureChangeLabel[name];
    if (structure?.always) explained.push(structureBlockMessage(isWordXml ? packagePlace(file) : file, structure.label));
    const fate = cleanElementFate(file, element, open, removedParts);
    if (fate === 'remove') return '';
    const content = cleanRange(openEnd, closeStart, children, insideDeletedRevision || fate === 'delete');
    if (fate === 'delete') return '';
    if (fate === 'unwrap') return content;
    // QA R4: a paragraph whose mark is a tracked deletion and whose whole content was deleted goes away with its mark,
    // so the clean export never leaves an empty numbered item ("2)") behind. A paragraph holding a section break stays.
    if (isWordXml && name === 'w:p' && deletedParagraphMark(element) && paragraphLeftEmpty(content)) return '';
    return open + content + xml.slice(closeStart, end);
  }

  /** `<w:p><w:pPr>…<w:rPr>…<w:del/>…</w:rPr>…</w:pPr>` without a section break in the paragraph properties. */
  function deletedParagraphMark(p: XmlElementSpan): boolean {
    const pPr = p.children.find((child) => child.name === 'w:pPr');
    if (!pPr || pPr.children.some((child) => child.name === 'w:sectPr')) return false;
    const rPr = pPr.children.find((child) => child.name === 'w:rPr');
    return Boolean(rPr?.children.some((child) => child.name === 'w:del'));
  }

  /** The cleaned content of a paragraph holds nothing but its properties (no run, field, bookmark, drawing…). */
  function paragraphLeftEmpty(content: string): boolean {
    const withoutProps = content.replace(/<w:pPr\b[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/, '');
    // Any element counts as content (also m:oMath, mc:AlternateContent), except a proofing mark.
    return !/<(?![/!?])(?!w:proofErr\b)[A-Za-z_]/.test(withoutProps);
  }

  const cleaned = repairParagraphContainers(cleanRange(0, xml.length, roots), { stories: true });
  if (!isWordXml && cleaned !== xml && !explained.length && !unresolved && !foreign) {
    try {
      new SaxesParser({ xmlns: true }).write(cleaned).close();
    } catch {
      const detail = indexXmlElements(cleaned).length === 0
        ? 'po rozstrzygnięciu zmian część nie miałaby elementu głównego XML.'
        : 'rozstrzygnięcie zmian pozostawiłoby niepoprawny składniowo XML.';
      explained.push(`Eksport czysty (.final.docx) jest zablokowany. Część pakietu ${file}: ${detail}`);
    }
  }
  return { xml: cleaned, explained, unresolved, foreign };
}

export async function cleanDocxParts(
  buffer: Uint8Array,
  allowedAuthors: ReadonlySet<string> | undefined,
  exportAuthor: string,
): Promise<Uint8Array> {
  const nestedAuthors = allowedAuthors ?? new Set(['Asystent', exportAuthor]);
  const zip = await JSZip.loadAsync(buffer);
  const found = await findCommentParts(zip);
  const removedParts = new Set([...found.comments, ...found.extended, ...found.ids, ...found.extensible]);
  const foreignParts = new Set<string>();
  const unresolvedParts = new Set<string>();
  const explained = new Set<string>();
  for (const name of new Set([...await xmlPartNames(zip), ...[...removedParts].filter((part) => zip.file(part))])) {
    const entry = zip.file(name)!;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const roots = indexXmlElements(xml);
    if (wordXmlPart.test(entry.name)) assertConsistentExportAuthors(xml, entry.name, roots, 'Asystent', nestedAuthors, false);
    const part = cleanXmlPart(entry.name, xml, roots, allowedAuthors, nestedAuthors, removedParts);
    part.explained.forEach((message) => explained.add(message));
    if (part.foreign) foreignParts.add(entry.name);
    if (part.unresolved) unresolvedParts.add(entry.name);
    if (part.xml === null) zip.remove(entry.name);
    else if (part.xml !== xml) zip.file(entry.name, declaredAsUtf8(part.xml));
  }
  if (explained.size > 0) {
    throw new Error([...explained].sort().join(' '));
  }
  if (unresolvedParts.size > 0) {
    throw new Error(unresolvedContentControlsMessage(unresolvedParts));
  }
  if (foreignParts.size > 0) {
    throw new Error(foreignPackageRevisionsMessage(foreignParts));
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export interface ExportPartSources {
  /** Body, headers, footers, notes and numbering: word/*.xml parts the engine indexes as stories. */
  story: Iterable<readonly [string, { xml: string }]>;
  /** The other word/*.xml parts. */
  passive: Iterable<{ file: string; xml: string }>;
  /** Every other XML or relationship part of the package. */
  package: Iterable<{ file: string; xml: string }>;
}

/**
 * Assistant identities that would stop a client export. `redline` lists everything that
 * stops the .klient.docx export; `clean` the subset that also stops .final.docx.
 */
export function clientExportBlockerListsFromParts(
  parts: ExportPartSources,
  lawyerAuthor?: string,
): { redline: string[]; clean: string[] } {
  const redline: string[] = [];
  const clean: string[] = [];
  const own = new Set(['Asystent', ...(lawyerAuthor?.trim() ? [lawyerAuthor.trim()] : [])]);
  function inspectPart(file: string, xml: string): void {
    if (!identityAttributeHint.test(xml)) return;
    const roots = indexXmlElements(xml);
    const removed = wordXmlPart.test(file) ? customXmlRangeCleanup(file, xml, roots, own).acceptable : undefined;
    for (const issue of clientExportAuthorIssues(xml, file, roots, 'Asystent', own, true, false, removed)) {
      if (!redline.includes(issue.message)) redline.push(issue.message);
      if (issue.blocksClean && !clean.includes(issue.message)) clean.push(issue.message);
    }
  }
  for (const [file, { xml }] of parts.story) inspectPart(file, xml);
  for (const { file, xml } of parts.passive) inspectPart(file, xml);
  for (const { file, xml } of parts.package) {
    redline.push(...packageIdentityBlockers(xml, file, 'Asystent'));
    const part = cleanXmlPart(file, xml, indexXmlElements(xml), own, own);
    clean.push(...part.explained);
    if (part.unresolved) clean.push(unresolvedContentControlsMessage([file]));
    if (part.foreign) clean.push(foreignPackageRevisionsMessage([file]));
    if (part.xml !== null && !part.explained.length && !part.unresolved && !part.foreign) {
      clean.push(...packageIdentityBlockers(part.xml, file, 'Asystent'));
    }
  }
  return { redline: [...new Set(redline)], clean: [...new Set(clean)] };
}

/** Sorts the XML parts of a package into the three groups the blocker lists read. */
export async function readExportPartSources(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<ExportPartSources> {
  const pkg = await readZipPackage(bytes);
  const story: Array<[string, { xml: string }]> = [];
  const passive: Array<{ file: string; xml: string }> = [];
  const packageParts: Array<{ file: string; xml: string }> = [];
  const xmlNames = new Set(await xmlPartNames(pkg));
  for (const name of pkg.paths()) {
    if (!wordXmlPart.test(name)) {
      if (!xmlNames.has(name)) continue;
      const xml = await pkg.xmlText(name);
      if (xml !== undefined) packageParts.push({ file: name, xml });
      continue;
    }
    const xml = await pkg.xmlText(name);
    if (xml === undefined) continue;
    if (name === bodyPartName || storyPartName.test(name) || /^word\/numbering\.xml$/i.test(name)) {
      story.push([name, { xml }]);
    } else {
      passive.push({ file: name, xml });
    }
  }
  return { story, passive, package: packageParts };
}

/** The same lists, read from the bytes of a package (any engine). */
export async function clientExportBlockerListsFromBytes(
  bytes: Uint8Array | ArrayBuffer | Buffer,
  lawyerAuthor?: string,
): Promise<{ redline: string[]; clean: string[] }> {
  return clientExportBlockerListsFromParts(await readExportPartSources(bytes), lawyerAuthor);
}

export interface ExportBytesOptions {
  mode: ExportMode;
  lawyerAuthor: string;
  forbiddenLeakTokens?: string[];
  originalZipBytes?: Uint8Array | ArrayBuffer | Buffer;
  cleanRevisionAuthors?: ReadonlySet<string>;
  /** R-WC5 (additive): lawyer-confirmed author aliases to rewrite to lawyerAuthor (and drop from people.xml on clean export). */
  remapAliases?: readonly string[];
  /** The redline leaves the assistant's comments out: the person record of the assistant then has no use (the clean export never has one). */
  assistantCommentsLeftOut?: boolean;
}

export interface ExportBytesResult {
  buffer: Uint8Array;
  exportDateMinute: string;
  authorRemappedCount: number;
  revisionDateUpdatedCount: number;
  rsidStrippedCount: number;
  assistantLeakCount: number;
  leakAudit: ZipLeakAudit;
  /** Attributes, declarations, tokens and elements of the folio engine taken out of the package (R4). */
  folioMarkupRemovedCount: number;
}

/** Takes the markup of the folio engine out of every XML and relationship part; the other parts stay as they are. */
export async function stripFolioMarkupFromZip(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<{ buffer: Uint8Array; removed: number }> {
  const pkg = await readZipPackage(bytes);
  let removed = 0;
  const rewritten: Array<{ name: string; xml: string }> = [];
  for (const name of await xmlPartNames(pkg)) {
    const xml = await pkg.xmlText(name);
    if (xml === undefined) continue;
    const stripped = stripFolioMarkup(xml);
    if (stripped.removed === 0) continue;
    removed += stripped.removed;
    rewritten.push({ name, xml: declaredAsUtf8(stripped.xml) });
  }
  if (removed === 0) return { buffer: bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes as ArrayBuffer), removed };
  const zip = await JSZip.loadAsync(bytes);
  for (const { name, xml } of rewritten) zip.file(name, xml);
  return { buffer: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), removed };
}

/**
 * Turns the serialised working copy (bytes from the engine) into the file for the other side:
 * clean mode resolves the open changes first, then the assistant becomes the lawyer, rsids are
 * stripped and the package is scanned for leaks. The engine only has to supply the bytes.
 */
export async function exportBytesForClient(
  serialized: Uint8Array,
  options: ExportBytesOptions,
): Promise<ExportBytesResult> {
  const safeAuthor = options.lawyerAuthor.trim() || 'Radca Prawny';
  if (isAssistantName(safeAuthor)) throw new Error(assistantExportNameMessage);
  const exportDateMinute = roundDateToMinuteIso();
  await assertCanonicalNamespaces(serialized);
  // The working copy keeps the markup of the folio engine; the file for the other side never carries it.
  const { buffer: plain, removed: folioMarkupRemovedCount } = await stripFolioMarkupFromZip(serialized);
  // R4b: the person record of the assistant (userId, providerId) goes when nothing of the assistant's comments is left.
  let withoutPeople = options.mode === 'clean' || options.assistantCommentsLeftOut
    ? (await dropAssistantPeople(plain)).buffer
    : plain;
  // R-WC5: in clean mode, drop person records of confirmed aliases as well (all their revisions and comments are resolved).
  if (options.mode === 'clean' && options.remapAliases && options.remapAliases.length > 0) {
    withoutPeople = (await dropPeopleOf(withoutPeople, new Set(options.remapAliases))).buffer;
  }
  const raw = options.mode === 'clean'
    ? await cleanDocxParts(withoutPeople, options.cleanRevisionAuthors, safeAuthor)
    : withoutPeople;
  // R4c: fail closed. After the comments were taken out, no comment part, relationship, marker or reference may remain.
  if (options.mode === 'clean') {
    await assertNoCommentRemnants(raw);
    await assertNoNewDanglingRelationships(serialized, raw);
  }
  const remapped = await remapAssistantAuthorInDocxZip(raw, 'Asystent', safeAuthor, {
    exportDateMinute,
    forbiddenLeakTokens: options.forbiddenLeakTokens,
    originalZipBytes: options.originalZipBytes,
    ownAuthors: options.cleanRevisionAuthors,
    remapAliases: options.remapAliases,
  });
  return { ...remapped, folioMarkupRemovedCount };
}
