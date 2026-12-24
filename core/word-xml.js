import { NS_W } from './types.js';

/**
 * Returns true when a node is a WordprocessingML element with the given local name.
 *
 * @param {Node|null|undefined} node - Candidate node
 * @param {string} localName - Word local name, for example `r` or `tbl`
 * @returns {boolean}
 */
export function isWordElement(node, localName) {
    if (!node || node.nodeType !== 1) return false;
    if (node.namespaceURI === NS_W && node.localName === localName) return true;
    const nodeName = String(node.nodeName || '');
    return nodeName === `w:${localName}` || nodeName === localName;
}

/**
 * Creates a WordprocessingML element using namespace-aware DOM APIs when available.
 *
 * @param {Document} xmlDoc - Target document
 * @param {string} qualifiedName - Qualified name, for example `w:r`
 * @returns {Element}
 */
export function createWordElement(xmlDoc, qualifiedName) {
    return typeof xmlDoc.createElementNS === 'function'
        ? xmlDoc.createElementNS(NS_W, qualifiedName)
        : xmlDoc.createElement(qualifiedName);
}

function wordElementsByLocalName(xmlDoc, localName) {
    const namespaced = Array.from(xmlDoc?.getElementsByTagNameNS?.(NS_W, localName) || []);
    if (namespaced.length > 0) return namespaced;
    return Array.from(xmlDoc?.getElementsByTagName?.('*') || []).filter(node => isWordElement(node, localName));
}

// Keep revision discovery and author discovery on the same taxonomy. Cell
// markers are included for fail-closed detection even though selective
// acceptance/rejection of those structural revisions is not yet supported.
const TRACKED_CHANGE_NAMES = [
    'ins',
    'del',
    'moveFrom',
    'moveTo',
    'moveFromRangeStart',
    'moveFromRangeEnd',
    'moveToRangeStart',
    'moveToRangeEnd',
    'rPrChange',
    'pPrChange',
    'tblPrChange',
    'trPrChange',
    'tcPrChange',
    'cellIns',
    'cellDel'
];

const TEXT_FORMATTING_CHANGE_NAMES = ['rPrChange', 'pPrChange'];
const TABLE_FORMATTING_CHANGE_NAMES = ['tblPrChange', 'trPrChange', 'tcPrChange'];

/**
 * Returns true if a document or fragment contains Word tracked-change markup.
 *
 * @param {Document|Element} xmlDoc - Parsed OOXML document or element
 * @returns {boolean}
 */
export function containsTrackedChanges(xmlDoc) {
    return TRACKED_CHANGE_NAMES.some(localName => wordElementsByLocalName(xmlDoc, localName).length > 0);
}

/**
 * Returns true when every tracked change in the document or fragment is a formatting change of a
 * run or a paragraph (`w:rPrChange`, `w:pPrChange`). Such revisions live in the properties and do
 * not change the text, so new text revisions can be layered around them without first restoring a
 * baseline.
 *
 * @param {Document|Element} xmlDoc - Parsed OOXML document or element
 * @param {{ includeTableProperties?: boolean }} [options] - Also count table, row and cell property
 *   changes (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`) as formatting
 * @returns {boolean}
 */
export function containsOnlyFormattingRevisions(xmlDoc, options = {}) {
    const isFormatting = localName => TEXT_FORMATTING_CHANGE_NAMES.includes(localName)
        || (options.includeTableProperties === true && TABLE_FORMATTING_CHANGE_NAMES.includes(localName));
    return TRACKED_CHANGE_NAMES.some(localName => isFormatting(localName) && wordElementsByLocalName(xmlDoc, localName).length > 0)
        && TRACKED_CHANGE_NAMES.every(localName => isFormatting(localName) || wordElementsByLocalName(xmlDoc, localName).length === 0);
}

/**
 * Collects all distinct author names from tracked changes in the given XML document or element.
 *
 * @param {Document|Element|null|undefined} xmlDocOrElement
 * @returns {string[]} Sorted unique list of author names.
 */
export function getTrackedChangeAuthors(xmlDocOrElement) {
    if (!xmlDocOrElement) return [];
    const authors = new Set();
    for (const localName of TRACKED_CHANGE_NAMES) {
        for (const node of wordElementsByLocalName(xmlDocOrElement, localName)) {
            const author = node.getAttribute?.('w:author')
                || node.getAttribute?.('author')
                || (typeof node.getAttributeNS === 'function' ? node.getAttributeNS(NS_W, 'author') : null);
            if (author && typeof author === 'string' && author.trim()) {
                authors.add(author.trim());
            }
        }
    }
    return [...authors].sort();
}

/**
 * Classifies the shape of an OOXML payload.
 *
 * @param {string} oxml - OOXML payload
 * @returns {'package'|'document'|'fragment'}
 */
export function classifyOoxmlSourceType(oxml) {
    const trimmed = String(oxml || '').trim();
    if (/^<\?xml\b[^>]*>\s*<pkg:package\b/i.test(trimmed) || /^<pkg:package\b/i.test(trimmed)) {
        return 'package';
    }
    if (/^<\?xml\b[^>]*>\s*<(?:w:)?document\b/i.test(trimmed) || /^<(?:w:)?document\b/i.test(trimmed)) {
        return 'document';
    }
    return 'fragment';
}

/**
 * Adds `sourceType` metadata to OOXML result objects without changing payloads.
 *
 * @template T
 * @param {T & { oxml?: string, sourceType?: 'package'|'document'|'fragment' }} result - Result object
 * @returns {T & { sourceType?: 'package'|'document'|'fragment' }}
 */
export function withOoxmlSourceType(result) {
    if (!result || typeof result !== 'object' || result.sourceType || typeof result.oxml !== 'string') {
        return result;
    }
    return { ...result, sourceType: classifyOoxmlSourceType(result.oxml) };
}

/**
 * Returns true if any tracked change in the node lacks a non-blank author.
 * Same-author checks treat such a revision as another reviewer's, because
 * `getTrackedChangeAuthors` omits it.
 *
 * @param {Document|Element|null|undefined} node
 * @returns {boolean}
 */
export function hasUnattributedTrackedChange(node) {
    if (!node) return false;
    for (const localName of TRACKED_CHANGE_NAMES) {
        for (const change of wordElementsByLocalName(node, localName)) {
            const author = change.getAttribute?.('w:author')
                || change.getAttribute?.('author')
                || (typeof change.getAttributeNS === 'function' ? change.getAttributeNS(NS_W, 'author') : null);
            if (!author || !String(author).trim()) return true;
        }
    }
    return false;
}

/**
 * The run and paragraph formatting changes of other reviewers, when those are the only changes other
 * reviewers have in the node; otherwise an empty array. Unattributed changes count as another
 * reviewer's. The current author's own changes, of any kind, do not matter.
 *
 * Such changes leave the text alone, so a text edit can be layered around them without accepting,
 * rejecting or splitting anyone's text history. Table, row and cell property changes are not included.
 *
 * @param {Document|Element|null|undefined} node
 * @param {string} author
 * @returns {Element[]}
 */
export function getForeignFormattingOnlyRevisions(node, author) {
    if (!node) return [];
    const own = String(author || '').trim().toLowerCase();
    const found = [];
    for (const localName of TRACKED_CHANGE_NAMES) {
        for (const change of wordElementsByLocalName(node, localName)) {
            const changeAuthor = change.getAttribute?.('w:author')
                || change.getAttribute?.('author')
                || (typeof change.getAttributeNS === 'function' ? change.getAttributeNS(NS_W, 'author') : null);
            const name = String(changeAuthor || '').trim().toLowerCase();
            if (name && name === own) continue;
            if (!TEXT_FORMATTING_CHANGE_NAMES.includes(localName)) return [];
            found.push(change);
        }
    }
    return found;
}

/**
 * Resolves `existingRevisions: 'auto'` for one target. A target without tracked
 * changes, or whose changes are all by `author`, merges same-author history;
 * any other or unattributed reviewer's change selects 'slice-cross-author',
 * which preserves that history. Other policies are returned unchanged.
 * @param {string|null|undefined} policy
 * @param {Node|Array<Node>} node - target paragraph, scope element or document, or every paragraph of a range
 * @param {string} author
 * @returns {string|null|undefined}
 */
export function resolveExistingRevisionsPolicy(policy, node, author) {
    if (policy !== 'auto') return policy;
    const nodes = (Array.isArray(node) ? node : [node]).filter(Boolean);
    const own = String(author || '').trim().toLowerCase();
    const foreign = nodes.some(item => containsTrackedChanges(item) && (
        hasUnattributedTrackedChange(item)
        || getTrackedChangeAuthors(item).some(name => name.trim().toLowerCase() !== own)
    ));
    return foreign ? 'slice-cross-author' : 'merge-same-author';
}
