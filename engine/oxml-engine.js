/**
 * OOXML Engine V5.1 - Hybrid Mode
 *
 * Router/orchestrator for formatting/text reconciliation modes.
 */

import { preprocessMarkdown } from '../pipeline/markdown-processor.js';
import { isListTargetLoose } from '../pipeline/list-markers.js';
import { ReconciliationPipeline } from '../pipeline/pipeline.js';
import { ingestOoxml, detectNumberingContext } from '../pipeline/ingestion.js';
import { executeListGeneration } from '../pipeline/list-generation.js';
import { analyzeStructuredContent } from '../pipeline/structured-content.js';
import { sourceNamespacesFromOoxml, wrapInDocumentFragment } from '../pipeline/serialization.js';
import {
    getElementsByTagNSOrTag,
    getXmlParseError
} from '../core/xml-query.js';
import { createSerializer, parseOoxmlSafe, serializeXml } from '../adapters/xml-adapter.js';
import { log, error } from '../adapters/logger.js';
import { buildTextSpansFromParagraphs, extractFormattingFromOoxml } from './format-extraction.js';
import {
    applyFormatRemovalAsSurgicalReplacement,
    applyFormatOnlyChangesSurgical
} from './format-application.js';
import { buildParagraphInfos, findMatchingParagraphInfo, getContainingParagraph } from './format-paragraph-targeting.js';
import { detectTableCellContext, serializeParagraphOnly } from './table-cell-context.js';
import { applySurgicalMode } from './surgical-mode.js';
import { applyReconstructionMode } from './reconstruction-mode.js';
import { applyTableReconciliation, applyTextToTableTransformation } from './table-mode.js';
import { getDefaultAuthor } from '../adapters/config.js';
import { containsOnlyFormattingRevisions, containsTrackedChanges, getForeignFormattingOnlyRevisions, getTrackedChangeAuthors, hasUnattributedTrackedChange, resolveExistingRevisionsPolicy, withOoxmlSourceType } from '../core/word-xml.js';
import { clonePropertiesWithoutRevisionHistory, refreshRunPropertyChangeIds } from '../core/revision-cloning.js';
import {
    NS_W,
    RevisionIdAllocator,
    seedRevisionIdsFromDocument
} from '../core/types.js';
import { acceptTrackedChangesInOoxml, rejectTrackedChangesInOoxml } from '../services/revision-comment-management.js';
import { extractCanonicalParagraphText } from '../core/paragraph-text.js';
import { getCurrentParagraphProperties } from '../core/current-properties.js';
import { getDocumentParagraphs } from './format-extraction.js';
import { isDiffTokenLimitError } from '../pipeline/diff-engine.js';
import { NumberingService } from '../services/numbering-service.js';
import { recordRouteSelection } from './route-selection.js';
import { restoreParagraphMarkInserted } from './paragraph-mark-revisions.js';
import { inspectForeignDeletedParagraphTarget } from '../core/paragraph-revision-safety.js';

function getCommentIdsInOoxml(node) {
    const ids = new Set();
    for (const localName of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
        for (const marker of getElementsByTagNSOrTag(node, NS_W, localName)) {
            const id = marker.getAttribute?.('w:id') || marker.getAttribute?.('id');
            if (id !== '') ids.add(id);
        }
    }
    return [...ids].sort((a, b) => Number(a) - Number(b) || a.localeCompare(b));
}

function directWordChild(node, localName) {
    return Array.from(node?.childNodes || []).find(child => (
        child?.nodeType === 1
        && child.namespaceURI === NS_W
        && child.localName === localName
    )) || null;
}

function insertedParagraphMarkMetadata(paragraph, author) {
    const marker = directWordChild(directWordChild(directWordChild(paragraph, 'pPr'), 'rPr'), 'ins');
    if (!marker) return null;
    const markerAuthor = marker.getAttribute('w:author') || marker.getAttributeNS(NS_W, 'author') || '';
    if (markerAuthor.trim().toLowerCase() !== String(author || '').trim().toLowerCase()) return null;
    return {
        id: marker.getAttribute('w:id') || marker.getAttributeNS(NS_W, 'id') || '',
        author: markerAuthor,
        date: marker.getAttribute('w:date') || marker.getAttributeNS(NS_W, 'date') || ''
    };
}

function emptyParagraphBaseline(paragraph, serializer) {
    const clone = paragraph.cloneNode(false);
    const pPr = directWordChild(paragraph, 'pPr');
    if (pPr) clone.appendChild(clonePropertiesWithoutRevisionHistory(pPr));
    return serializer.serializeToString(clone);
}

/**
 * Baseline of a lone paragraph whose mark is a same-author pending insertion. Rejecting that
 * paragraph as a fragment removes it whole, because its content would merge into a following
 * paragraph the fragment does not hold. Content that predates the inserted mark (Word marks the
 * ORIGINAL paragraph's mark as inserted when paragraphs are added after it) must stay in the
 * baseline, so the mark is set aside, the paragraph's remaining revisions are rejected, and
 * `restoreInsertedParagraphMark` puts the mark back on the result.
 *
 * @returns {string|null} Baseline OOXML, or null when the paragraph has no content of its own
 */
function contentBaselineWithoutInsertedMark(paragraph, serializer, author) {
    const clone = paragraph.cloneNode(true);
    const rPr = directWordChild(directWordChild(clone, 'pPr'), 'rPr');
    const marker = directWordChild(rPr, 'ins');
    if (!marker) return null;
    rPr.removeChild(marker);
    const withoutMark = serializer.serializeToString(clone);
    const rejected = rejectTrackedChangesInOoxml(withoutMark, { author, _keepFormattingChanges: true });
    if (rejected.status === 'error') return null;
    const baseline = typeof rejected.oxml === 'string' && rejected.oxml.trim() ? rejected.oxml : withoutMark;
    const parsed = parseOoxmlSafe(baseline, 'text/xml');
    const baselineParagraph = parsed.doc?.documentElement?.localName === 'p'
        ? parsed.doc.documentElement
        : (parsed.doc ? getDocumentParagraphs(parsed.doc)[0] : null);
    if (!baselineParagraph || !extractCanonicalParagraphText(baselineParagraph)) return null;
    return baseline;
}

/**
 * A run that carries a kept formatting revision can be split by the new edit, which copies its
 * `w:rPrChange` (and the revision id) onto each piece. Later copies get a fresh id.
 */
function refreshDuplicatedRunFormattingRevisionIds(oxml, allocator) {
    if (typeof oxml !== 'string' || !oxml.includes('rPrChange')) return oxml;
    const parsed = parseOoxmlSafe(oxml, 'text/xml');
    if (!parsed.doc || parsed.error) return oxml;
    const seen = new Set();
    let refreshed = false;
    for (const change of getElementsByTagNSOrTag(parsed.doc, NS_W, 'rPrChange')) {
        const id = change.getAttribute('w:id') || change.getAttributeNS(NS_W, 'id') || '';
        if (!seen.has(id)) {
            seen.add(id);
            continue;
        }
        refreshRunPropertyChangeIds(change, allocator);
        refreshed = true;
    }
    return refreshed ? serializeXml(parsed.doc) : oxml;
}

/**
 * Text the editing author inserts during a cross-author slice copies the split run's properties, including another
 * reviewer's pending `w:rPrChange`. That would attribute a formatting change on new text to the other reviewer, so it
 * is removed from insertions this operation created (ids absent from the source). The formatting itself stays.
 */
function stripForeignRunFormattingFromNewInsertions(oxml, author, sourceInsertionIds) {
    if (typeof oxml !== 'string' || !oxml.includes('rPrChange')) return oxml;
    const parsed = parseOoxmlSafe(oxml, 'text/xml');
    if (!parsed.doc || parsed.error) return oxml;
    const currentAuthor = String(author || '').trim().toLowerCase();
    let changed = false;
    for (const insertion of getElementsByTagNSOrTag(parsed.doc, NS_W, 'ins')) {
        const id = insertion.getAttribute('w:id') || insertion.getAttributeNS(NS_W, 'id') || '';
        const insertionAuthor = String(insertion.getAttribute('w:author') || '').trim().toLowerCase();
        if (sourceInsertionIds.has(id) || insertionAuthor !== currentAuthor) continue;
        for (const change of getElementsByTagNSOrTag(insertion, NS_W, 'rPrChange')) {
            const changeAuthor = String(change.getAttribute('w:author') || '').trim().toLowerCase();
            if (changeAuthor === currentAuthor || !change.parentNode) continue;
            change.parentNode.removeChild(change);
            changed = true;
        }
    }
    return changed ? serializeXml(parsed.doc) : oxml;
}

function restoreInsertedParagraphMark(oxml, metadata) {
    if (!metadata || typeof oxml !== 'string' || !oxml.trim()) return oxml;
    const parsed = parseOoxmlSafe(oxml, 'text/xml');
    if (!parsed.doc || parsed.error) return oxml;
    const paragraph = parsed.doc.documentElement?.localName === 'p'
        ? parsed.doc.documentElement
        : getDocumentParagraphs(parsed.doc)[0];
    if (!paragraph) return oxml;

    restoreParagraphMarkInserted(paragraph, metadata);
    return serializeXml(parsed.doc);
}

const revisionIdOf = node => node.getAttribute('w:id') || node.getAttributeNS?.(NS_W, 'id') || '';

/** True when every listed run or paragraph formatting change is still in the output. */
function keepsFormattingRevisions(oxml, ids) {
    const doc = parseOoxmlSafe(oxml, 'text/xml').doc;
    if (!doc) return false;
    const present = new Set(['rPrChange', 'pPrChange'].flatMap(name => getElementsByTagNSOrTag(doc, NS_W, name).map(revisionIdOf)));
    return [...ids].every(id => present.has(id));
}

/**
 * Applies redline track changes to OOXML by modifying the DOM in-place.
 *
 * @param {string} oxml - Original OOXML string
 * @param {string} originalText - Original plain text
 * @param {string} modifiedText - New text (may contain markdown)
 * @param {Object} [options={}] - Options
 * @param {string} [options.author='AI'] - Author for track changes
 * @param {string|null} [options.targetParagraphId=null] - Preferred paragraph identity for table wrappers
 * @param {'merge-same-author'|'slice-cross-author'|'reject-input'|'accept-all-first'|'accept-all-first-keep-normalized'} [options.existingRevisions='merge-same-author'] - Policy for source OOXML with tracked changes
 * @param {boolean} [options.removeFormatting=false] - Remove existing core formatting when text is otherwise unchanged
 * @param {boolean} [options.sanitizeInput=false] - Strip a standalone leading assistant preface line
 * @returns {Promise<{ oxml: string, hasChanges: boolean, sourceType?: 'package'|'document'|'fragment', status?: 'ok'|'no-op'|'error', error?: { code: string, message: string } }>}
 */
export async function applyRedlineToOxml(oxml, originalText, modifiedText, options = {}) {
    const inputOoxml = oxml;
    let workingOoxml = oxml;
    originalText = typeof originalText === 'string' ? originalText : String(originalText ?? '');
    const requestedSourceText = originalText;
    modifiedText = typeof modifiedText === 'string' ? modifiedText : String(modifiedText ?? '');
    const generateRedlines = options.generateRedlines ?? true;
    const author = options.author || getDefaultAuthor();
    const serializer = createSerializer();
    let parseWarnings = [];
    const operationWarnings = [];
    let normalizedExistingRevisions = false;
    let preservedInsertedParagraphMark = null;
    let keptRunFormattingRevisions = false;
    let crossAuthorSourceInsertionIds = null;
    let protectedForeignFormattingIds = null;
    let editsAroundForeignFormatting = false;
    let existingRevisionsPolicy = options.existingRevisions || 'merge-same-author';
    const keepNormalizedNoOp = existingRevisionsPolicy === 'accept-all-first-keep-normalized';
    const finalize = result => {
        const withStatus = { ...result };
        if (normalizedExistingRevisions && withStatus.hasChanges === false && withStatus.status !== 'error') {
            if (existingRevisionsPolicy === 'merge-same-author' || existingRevisionsPolicy === 'slice-cross-author') {
                withStatus.oxml = workingOoxml;
                withStatus.hasChanges = true;
                withStatus.warnings = [
                    ...(Array.isArray(withStatus.warnings) ? withStatus.warnings : []),
                    'Previous revisions by the same author were reverted to baseline.'
                ];
            } else if (keepNormalizedNoOp) {
                withStatus.oxml = workingOoxml;
                withStatus.hasChanges = true;
                withStatus.warnings = [
                    ...(Array.isArray(withStatus.warnings) ? withStatus.warnings : []),
                    'Existing revisions were accepted before redlining.'
                ];
            } else {
                withStatus.oxml = inputOoxml;
            }
        }
        const warnings = [...parseWarnings, ...operationWarnings, ...(Array.isArray(withStatus.warnings) ? withStatus.warnings : [])];
        if (warnings.length > 0) {
            withStatus.warnings = [...new Set(warnings)];
        }
        if (!withStatus.status) {
            withStatus.status = withStatus.hasChanges ? 'ok' : 'no-op';
        }
        if (keptRunFormattingRevisions && withStatus.hasChanges && withStatus.status !== 'error') {
            if (crossAuthorSourceInsertionIds) {
                withStatus.oxml = stripForeignRunFormattingFromNewInsertions(withStatus.oxml, author, crossAuthorSourceInsertionIds);
            }
            withStatus.oxml = refreshDuplicatedRunFormattingRevisionIds(withStatus.oxml, revisionIdAllocator);
        }
        // Fail closed as the policy always did when the edit cannot be made around that formatting: either the
        // output lost a formatting change, or slicing could not produce the text (a paragraph turned into a list).
        if (editsAroundForeignFormatting && (withStatus.status === 'error'
            ? withStatus.error?.code === 'PATCH_ROUNDTRIP_MISMATCH'
            : withStatus.hasChanges && protectedForeignFormattingIds
                && !keepsFormattingRevisions(withStatus.oxml, protectedForeignFormattingIds))) {
            return withOoxmlSourceType({
                oxml: inputOoxml,
                hasChanges: false,
                status: 'error',
                error: {
                    code: 'EXISTING_REVISIONS',
                    message: 'This edit cannot be made without disturbing another reviewer\'s pending formatting change, so it was refused. Make a smaller text edit, or ask for the formatting change to be accepted or rejected first.',
                    currentPolicy: 'merge-same-author'
                }
            });
        }
        if (preservedInsertedParagraphMark && withStatus.hasChanges && typeof withStatus.oxml === 'string') {
            withStatus.oxml = restoreInsertedParagraphMark(withStatus.oxml, preservedInsertedParagraphMark);
        }
        return withOoxmlSourceType(withStatus);
    };
    const finalizeUnchanged = () => {
        if (normalizedExistingRevisions && keepNormalizedNoOp) {
            return finalize({
                oxml: workingOoxml,
                hasChanges: true,
                warnings: ['Existing revisions were accepted before redlining.']
            });
        }
        return finalize({ oxml: inputOoxml, hasChanges: false });
    };

    const parsed = parseOoxmlSafe(inputOoxml, 'text/xml');
    parseWarnings = parsed.warnings;
    let xmlDoc = parsed.doc;
    if (existingRevisionsPolicy === 'auto') {
        existingRevisionsPolicy = resolveExistingRevisionsPolicy('auto', xmlDoc, author);
        options = { ...options, existingRevisions: existingRevisionsPolicy };
    }
    if (existingRevisionsPolicy === 'merge-same-author') {
        // Another reviewer's pending run or paragraph formatting is not text history, so the default
        // policy edits around it, the way slicing does. Anything else of theirs is still refused below.
        const foreignFormatting = getForeignFormattingOnlyRevisions(xmlDoc, author);
        if (foreignFormatting.length > 0) {
            log('[OxmlEngine] Other reviewers have formatting changes only; editing around them');
            editsAroundForeignFormatting = true;
            existingRevisionsPolicy = 'slice-cross-author';
            options = { ...options, existingRevisions: existingRevisionsPolicy };
            if (options.generateRedlines !== false) {
                protectedForeignFormattingIds = new Set(foreignFormatting.map(revisionIdOf).filter(Boolean));
            }
        }
    }

    const parseError = xmlDoc ? getXmlParseError(xmlDoc) : null;
    if (parsed.error || parseError) {
        const message = parsed.error?.message || parseError?.textContent || 'Could not parse OOXML input.';
        error('[OxmlEngine] XML parse error:', message);
        return finalize({
            oxml: inputOoxml,
            hasChanges: false,
            status: 'error',
            error: { code: 'PARSE_ERROR', message }
        });
    }
    const revisionIdAllocator = options?._revisionIdAllocator instanceof RevisionIdAllocator
        ? options._revisionIdAllocator
        : new RevisionIdAllocator();
    seedRevisionIdsFromDocument(xmlDoc, revisionIdAllocator);

    const inputParagraphs = xmlDoc.documentElement && String(xmlDoc.documentElement.localName || '').toLowerCase() === 'p'
        ? [xmlDoc.documentElement]
        : getDocumentParagraphs(xmlDoc);
    if (inputParagraphs.length === 1 && modifiedText.length > 0) {
        const resurrectionTarget = inspectForeignDeletedParagraphTarget(inputParagraphs[0], author);
        if (resurrectionTarget.matches) {
            const ownerAuthor = resurrectionTarget.ownerAuthor || 'unattributed';
            return finalize({
                oxml: inputOoxml,
                hasChanges: false,
                status: 'error',
                error: {
                    code: 'FOREIGN_PARAGRAPH_MARK_DELETION',
                    message: `Refusing to add visible text to a paragraph whose paragraph mark is deleted by another author (${ownerAuthor}). Use explicit paragraph restoration when supported.`,
                    ownerAuthor
                }
            });
        }
    }

    if (containsTrackedChanges(xmlDoc)) {
        if (existingRevisionsPolicy === 'merge-same-author' || existingRevisionsPolicy === 'slice-cross-author') {
            const authors = getTrackedChangeAuthors(xmlDoc);
            const currentAuthor = String(author || '').trim().toLowerCase();
            const isSameAuthor = authors.length > 0
                && !hasUnattributedTrackedChange(xmlDoc)
                && authors.every(a => a.trim().toLowerCase() === currentAuthor);
            if (isSameAuthor && containsOnlyFormattingRevisions(xmlDoc, { includeTableProperties: true })) {
                // Pending same-author formatting (a tracked bold, a tracked alignment) is not text
                // history: rejecting it to reach a baseline would drop the formatting from Accept All
                // without a trace. The properties stay and new text revisions are layered around them.
                log('[OxmlEngine] Existing same-author revisions are formatting only; keeping them in place');
                keptRunFormattingRevisions = true;
            } else if (isSameAuthor) {
                const commentIds = getCommentIdsInOoxml(xmlDoc);
                if (commentIds.length > 0) {
                    return finalize({
                        oxml: inputOoxml,
                        hasChanges: false,
                        status: 'error',
                        error: {
                            code: 'COMMENTED_CONTENT_MERGE',
                            message: 'Refusing to merge existing revisions in commented content because reverting the prior revisions could remove or orphan comment anchors.',
                            commentIds
                        }
                    });
                }
                log('[OxmlEngine] Existing revisions from same author detected; rejecting previous changes to merge against baseline');
                const soleParagraph = inputParagraphs.length === 1 ? inputParagraphs[0] : null;
                preservedInsertedParagraphMark = insertedParagraphMarkMetadata(soleParagraph, author);
                // Only the text history is merged against the baseline. Formatting changes stay
                // pending with their snapshots, so Accept All keeps them and Reject All restores them.
                const rejected = rejectTrackedChangesInOoxml(inputOoxml, { author, _keepFormattingChanges: true });
                if (rejected.status === 'error') return finalize(rejected);
                workingOoxml = preservedInsertedParagraphMark && !String(rejected.oxml || '').trim()
                    ? (contentBaselineWithoutInsertedMark(soleParagraph, serializer, author)
                        || emptyParagraphBaseline(soleParagraph, serializer))
                    : rejected.oxml;
                normalizedExistingRevisions = true;
                const rejectedParsed = parseOoxmlSafe(workingOoxml, 'text/xml');
                parseWarnings.push(...rejectedParsed.warnings);
                xmlDoc = rejectedParsed.doc;
                const rejectedParseError = xmlDoc ? getXmlParseError(xmlDoc) : null;
                if (rejectedParsed.error || rejectedParseError) {
                    const message = rejectedParsed.error?.message || rejectedParseError?.textContent || 'Could not parse OOXML after rejecting same-author revisions.';
                    error('[OxmlEngine] XML parse error after rejecting same-author revisions:', message);
                    return finalize({
                        oxml: inputOoxml,
                        hasChanges: false,
                        status: 'error',
                        error: {
                            code: 'PARSE_ERROR',
                            message
                        }
                    });
                }
                keptRunFormattingRevisions = getElementsByTagNSOrTag(xmlDoc, NS_W, 'rPrChange').length > 0;
                if (containsTrackedChanges(xmlDoc) && !containsOnlyFormattingRevisions(xmlDoc, { includeTableProperties: true })) {
                    return finalize({
                        oxml: inputOoxml,
                        hasChanges: false,
                        status: 'error',
                        error: {
                            code: 'UNSAFE_REVISION_NESTING',
                            message: 'Existing same-author revisions could not be completely restored to baseline; refusing to layer new revisions over unsupported revision markup.'
                        }
                    });
                }
                seedRevisionIdsFromDocument(xmlDoc, revisionIdAllocator);

                // Re-derive baseline text from the restored baseline OOXML:
                const paragraphsInDoc = xmlDoc.documentElement && String(xmlDoc.documentElement.localName || '').toLowerCase() === 'p'
                    ? [xmlDoc.documentElement]
                    : getDocumentParagraphs(xmlDoc);
                const baselineText = paragraphsInDoc.length > 0
                    ? paragraphsInDoc.map(p => extractCanonicalParagraphText(p)).join('\n')
                    : '';
                originalText = baselineText;
            } else if (existingRevisionsPolicy === 'merge-same-author') {
                log('[OxmlEngine] Existing revisions detected from another/unattributed author; refusing per merge-same-author policy');
                return finalize({
                    oxml: inputOoxml,
                    hasChanges: false,
                    status: 'error',
                    error: {
                        code: 'EXISTING_REVISIONS',
                        message: `Input OOXML contains tracked changes from another author (${authors.length ? authors.join(', ') : 'unattributed'}). Use existingRevisions: "slice-cross-author" for a surgical edit that preserves reviewer history; accepting or rejecting revisions requires separate authorization.`,
                        revisionAuthors: authors,
                        currentPolicy: existingRevisionsPolicy
                    }
                });
            } else {
                const hasMoveRevision = ['moveFrom', 'moveTo'].some(localName => {
                    return getElementsByTagNSOrTag(xmlDoc, NS_W, localName).length > 0;
                });
                if (hasMoveRevision) {
                    return finalize({
                        oxml: inputOoxml,
                        hasChanges: false,
                        status: 'error',
                        error: {
                            code: 'UNSAFE_REVISION_NESTING',
                            message: 'Cross-author slicing does not support pending move revisions.'
                        }
                    });
                }
                log('[OxmlEngine] Existing revisions retained for cross-author surgical slicing');
                // Splitting a run that carries another reviewer's pending formatting copies its w:rPrChange onto
                // every piece; each copy needs its own id, and the editing author's new text must not inherit it.
                if (getElementsByTagNSOrTag(xmlDoc, NS_W, 'rPrChange').length > 0) {
                    keptRunFormattingRevisions = true;
                    crossAuthorSourceInsertionIds = new Set(getElementsByTagNSOrTag(xmlDoc, NS_W, 'ins')
                        .map(node => node.getAttribute('w:id') || node.getAttributeNS(NS_W, 'id') || ''));
                }
            }
        } else if (existingRevisionsPolicy === 'accept-all-first' || existingRevisionsPolicy === 'accept-all-first-keep-normalized') {
            log('[OxmlEngine] Existing revisions detected; accepting all input revisions before redlining');
            const accepted = acceptTrackedChangesInOoxml(inputOoxml, { allAuthors: true });
            if (accepted.status === 'error') return finalize(accepted);
            workingOoxml = accepted.oxml;
            normalizedExistingRevisions = true;
            const acceptedParsed = parseOoxmlSafe(workingOoxml, 'text/xml');
            parseWarnings.push(...acceptedParsed.warnings);
            xmlDoc = acceptedParsed.doc;
            const acceptedParseError = xmlDoc ? getXmlParseError(xmlDoc) : null;
            if (acceptedParsed.error || acceptedParseError) {
                const message = acceptedParsed.error?.message || acceptedParseError?.textContent || 'Could not parse OOXML after accepting existing revisions.';
                error('[OxmlEngine] XML parse error after accepting existing revisions:', message);
                return finalize({
                    oxml: inputOoxml,
                    hasChanges: false,
                    status: 'error',
                    error: {
                        code: 'PARSE_ERROR',
                        message
                    }
                });
            }
            seedRevisionIdsFromDocument(xmlDoc, revisionIdAllocator);
        } else {
            log('[OxmlEngine] Existing revisions detected; rejecting input per existingRevisions policy');
            return finalize({
                oxml: inputOoxml,
                hasChanges: false,
                status: 'error',
                error: {
                    code: 'EXISTING_REVISIONS',
                    message: 'Input OOXML contains existing tracked changes and existingRevisions is "reject-input".'
                }
            });
        }
    }

    const initialTableCellContext = detectTableCellContext(xmlDoc, originalText, options);
    if (initialTableCellContext.hasTableWrapper && initialTableCellContext.targetParagraph && !options._isolatedTableCell) {
        log('[OxmlEngine] Isolating table-cell paragraph before diff');
        const isolatedOxml = serializeParagraphOnly(xmlDoc, initialTableCellContext.targetParagraph, serializer);
        const isolatedResult = await applyRedlineToOxml(isolatedOxml, originalText, modifiedText, {
            ...options,
            _isolatedTableCell: true
        });
        if (!isolatedResult.hasChanges && isolatedResult.status === 'no-op') {
            return finalizeUnchanged();
        }
        return isolatedResult;
    }

    let sanitizedText = options.sanitizeInput === true ? sanitizeAiResponse(modifiedText) : modifiedText;
    if (sanitizedText !== modifiedText) {
        operationWarnings.push('Input was sanitized; pass sanitizeInput: false to disable.');
    }
    let structuredAnalysis = null;
    if (options.structuredContent !== false && options.literalTextEdit !== true) {
        structuredAnalysis = analyzeStructuredContent(sanitizedText);
        if (!structuredAnalysis.valid) {
            if (options.explicitStructuredContent === true) {
                const message = structuredAnalysis.issues.map(issue => `${issue.code}: ${issue.message}`).join(' ');
                return finalize({
                    oxml: inputOoxml,
                    hasChanges: false,
                    status: 'error',
                    error: { code: 'STRUCTURED_CONTENT_INVALID', message },
                    warnings: structuredAnalysis.issues.map(issue => issue.message)
                });
            }
            structuredAnalysis = null;
        } else if (structuredAnalysis.requiresStructuredContent) {
            sanitizedText = structuredAnalysis.normalizedMarkdown;
        }
    }
    // A caller's structuredContent: false is the documented plain-text contract:
    // inline Markdown markers (`__`, `_`, `**`) stay literal text. Internal calls
    // that pass structuredContent: false still want inline Markdown, so only the
    // operation applier sets this flag.
    const { cleanText: cleanModifiedText, formatHints } = options.plainTextContent === true
        ? { cleanText: sanitizedText, formatHints: [] }
        : preprocessMarkdown(sanitizedText);

    // A range can include literal Markdown copied from the visible source.
    // Compare before same-author baseline normalization, including lines shifted
    // by insertions. A single paragraph can contain soft breaks.
    if (inputParagraphs.length > 1 && requestedSourceText.includes('\n') && formatHints.length > 0) {
        const originalLines = new Set(requestedSourceText.split(/\r?\n/));
        const cleanLines = cleanModifiedText.split(/\r?\n/);
        const ambiguous = sanitizedText.split(/\r?\n/).some((line, index) =>
            line !== cleanLines[index] && originalLines.has(line));
        if (ambiguous) {
            return finalize({
                oxml: inputOoxml,
                hasChanges: false,
                status: 'error',
                error: {
                    code: 'UNCHANGED_PARAGRAPH_MARKDOWN',
                    message: 'Markdown would change a line copied from the source range. Target only the paragraphs that need editing.'
                }
            });
        }
    }

    const { existingFormatHints, textSpans, paragraphs } = extractFormattingFromOoxml(xmlDoc);
    const hasLiteralTextChanges = existingRevisionsPolicy === 'slice-cross-author'
        ? cleanModifiedText !== originalText
        : cleanModifiedText.trim() !== originalText.trim();
    // Markdown list markers can equal manually typed ones ("A. ..." lines), so
    // an explicit structured-content request that turns plain paragraphs or
    // soft-break lines into a list is a change even when the text is identical.
    const hasListStructureChange = !hasLiteralTextChanges
        && options.explicitStructuredContent === true
        && isListTargetLoose(cleanModifiedText)
        && !sourceMatchesListShape(paragraphs, cleanModifiedText);
    const hasTextChanges = hasLiteralTextChanges || hasListStructureChange;
    const hasFormatHints = formatHints.length > 0;
    const hasExistingFormatting = existingFormatHints.length > 0;
    // Formatting spans carry only w:t text. Target matching also needs w:br,
    // w:cr and w:tab so host text with soft line breaks (Word's Paragraph.text
    // reports them as "\v") still matches its source paragraph.
    const { textSpans: targetSpans } = buildTextSpansFromParagraphs(paragraphs);
    const visibleText = targetSpans.map(span => textSpanVisibleText(span)).join('');
    const targetFound = originalText.includes('\n') || originalText.includes('\r')
        ? originalText
            .split(/\r?\n/)
            .map(normalizeTargetText)
            .filter(Boolean)
            .every(line => paragraphs.some(paragraph => {
                const paragraphText = targetSpans
                    .filter(span => span.paragraph === paragraph)
                    .map(textSpanVisibleText)
                    .join('');
                return normalizeTargetText(paragraphText).includes(line);
            }))
        : visibleText.includes(originalText.trim())
            || visibleText.replace(/[\t\n\u2011]/g, '').includes(originalText.trim().replace(/[\t\n\u2011]/g, ''))
            || normalizeTargetText(visibleText).includes(normalizeTargetText(originalText));
    if (
        hasTextChanges
        && typeof originalText === 'string'
        && originalText.trim()
        && !targetFound
    ) {
        log('[OxmlEngine] Target text not found in OOXML');
        return finalize({
            oxml: inputOoxml,
            hasChanges: false,
            status: 'error',
            error: {
                code: 'TARGET_NOT_FOUND',
                message: 'Original text was not found in the supplied OOXML.'
            }
        });
    }
    let paragraphInfos = null;
    const getParagraphInfos = () => {
        if (!paragraphInfos) {
            paragraphInfos = buildParagraphInfos(xmlDoc, paragraphs, textSpans);
        }
        return paragraphInfos;
    };
    const applyFormatOnlyWithOoxmlFallback = (precomputedContext = null) => {
        const formatResult = applyFormatOnlyChangesSurgical(
            xmlDoc,
            originalText,
            formatHints,
            serializer,
            author,
            generateRedlines,
            precomputedContext
        );
        if (!formatResult.useNativeApi) {
            return formatResult;
        }

        log('[OxmlEngine] Format-only surgical fallback signal encountered; retrying with OOXML reconstruction fallback');
        return applyReconstructionMode(
            xmlDoc,
            originalText,
            cleanModifiedText,
            serializer,
            author,
            formatHints,
            generateRedlines
        );
    };

    log(`[OxmlEngine] Text changes: ${hasTextChanges}, New format hints: ${formatHints.length}, Existing format hints: ${existingFormatHints.length}`);

    const needsFormatRemoval = options.removeFormatting === true
        && !hasTextChanges
        && !hasFormatHints
        && hasExistingFormatting;

    if (!hasTextChanges && !hasFormatHints && !hasExistingFormatting) {
        recordRouteSelection(options, 'noChange');
        log('[OxmlEngine] No text changes, no format hints, and no existing formatting detected');
        return finalizeUnchanged();
    }

    if (!hasTextChanges && !hasFormatHints && hasExistingFormatting && !needsFormatRemoval) {
        log('[OxmlEngine] No text or explicit formatting changes; preserving existing formatting');
        return finalizeUnchanged();
    }

    if (needsFormatRemoval) {
        recordRouteSelection(options, 'formatOnly', { removeFormatting: true });
        log('[OxmlEngine] Format REMOVAL detected: applying surgical replacement in OOXML');

        const tableCellCtx = initialTableCellContext;
        let targetParagraph = tableCellCtx.targetParagraph || null;

        if (!targetParagraph) {
            const matchedInfo = findMatchingParagraphInfo(getParagraphInfos(), originalText);
            if (matchedInfo) {
                targetParagraph = matchedInfo.paragraph;
            }
        }

        let filteredHints = existingFormatHints;
        if (targetParagraph) {
            filteredHints = existingFormatHints.filter(hint => {
                const hintParagraph = getContainingParagraph(hint.run);
                return hintParagraph === targetParagraph;
            });
        }

        const removalResult = applyFormatRemovalAsSurgicalReplacement(
            xmlDoc,
            textSpans,
            filteredHints,
            serializer,
            author,
            generateRedlines
        );

        if (tableCellCtx.hasTableWrapper && targetParagraph) {
            return finalize({
                oxml: serializeParagraphOnly(xmlDoc, targetParagraph, serializer),
                hasChanges: removalResult.hasChanges
            });
        }

        return finalize(removalResult);
    }

    if (!hasTextChanges && hasFormatHints) {
        recordRouteSelection(options, 'formatOnly', { removeFormatting: false });
        log(`[OxmlEngine] Format-only change detected: ${formatHints.length} format hints`);

        const tableCellCtx = initialTableCellContext;
        const precomputedFormatContext = {
            textSpans,
            paragraphs,
            paragraphInfos: getParagraphInfos()
        };
        if (tableCellCtx.hasTableWrapper && tableCellCtx.targetParagraph) {
            log('[OxmlEngine] Table cell context: applying formatting to target paragraph only');

            const formatResult = applyFormatOnlyWithOoxmlFallback(precomputedFormatContext);

            log('[OxmlEngine] Stripping table wrapper for table cell paragraph (format-only)');
            return finalize({
                oxml: serializeParagraphOnly(xmlDoc, tableCellCtx.targetParagraph, serializer),
                hasChanges: formatResult.hasChanges
            });
        }

        return finalize(applyFormatOnlyWithOoxmlFallback(precomputedFormatContext));
    }

    const tables = getElementsByTagNSOrTag(xmlDoc, NS_W, 'tbl');
    const hasTables = tables.length > 0;
    const isMarkdownTable = /^\|.+\|/.test(cleanModifiedText.trim()) && cleanModifiedText.includes('\n');
    // Localized replacements are literal text edits: marker-like lines ("A. ..." separated by
    // soft breaks) must not be re-interpreted as a request to build a numbered list.
    const isTargetList = options.literalTextEdit !== true && isListTargetLoose(cleanModifiedText);
    const isStructuredContent = options.structuredContent !== false && structuredAnalysis?.requiresStructuredContent === true;
    const tableCellContext = initialTableCellContext;

    const usesSurgicalTextMode = hasTables || existingRevisionsPolicy === 'slice-cross-author';
    log(`[OxmlEngine] Mode: ${usesSurgicalTextMode ? 'SURGICAL' : 'RECONSTRUCTION'}, formatHints: ${formatHints.length}, isMarkdownTable: ${isMarkdownTable}, isTargetList: ${isTargetList}, isTableCellParagraph: ${tableCellContext.isTableCellParagraph}`);

    try {
    if (isMarkdownTable && !hasTables) {
        recordRouteSelection(options, 'table', { transformation: 'text-to-table' });
        log('[OxmlEngine] Text-to-table transformation: generating new table from Markdown');
        return finalize(applyTextToTableTransformation(xmlDoc, cleanModifiedText, serializer, null, author, generateRedlines, { plainTextContent: options.plainTextContent === true }));
    }

    if (hasTables && isMarkdownTable) {
        recordRouteSelection(options, 'table', { transformation: 'table-reconciliation' });
        return finalize(applyTableReconciliation(xmlDoc, cleanModifiedText, serializer, null, author, generateRedlines, { plainTextContent: options.plainTextContent === true }));
    }
    if (usesSurgicalTextMode) {
        recordRouteSelection(options, 'surgical', { tableScoped: hasTables });
        const surgicalTarget = tableCellContext.hasTableWrapper && tableCellContext.targetParagraph
            ? tableCellContext.targetParagraph
            : null;
        if (surgicalTarget) {
            log('[OxmlEngine] Table cell edit: scoping surgical mode to target paragraph');
        }

        const result = applySurgicalMode(
            xmlDoc,
            originalText,
            cleanModifiedText,
            serializer,
            author,
            formatHints,
            generateRedlines,
            surgicalTarget,
            {},
            options
        );

        if (result.status === 'error' && result.error?.code === 'PATCH_ROUNDTRIP_MISMATCH') {
            return finalize({ ...result, oxml: inputOoxml, hasChanges: false });
        }

        if (tableCellContext.hasTableWrapper && result.hasChanges && tableCellContext.targetParagraph) {
            log('[OxmlEngine] Stripping table wrapper for table cell paragraph (surgical mode)');
            return finalize({ oxml: serializeParagraphOnly(xmlDoc, tableCellContext.targetParagraph, serializer), hasChanges: true });
        }
        return finalize(result);
    }
    if (isTargetList || isStructuredContent) {
        const sourceParagraphs = getElementsByTagNSOrTag(xmlDoc, NS_W, 'p');
        const useDirectListGeneration = sourceParagraphs.length === 1;
        recordRouteSelection(options, useDirectListGeneration ? 'listDirect' : 'listCompatibilityPipeline', {
            sourceParagraphCount: sourceParagraphs.length
        });
        log(`[OxmlEngine] 🎯 Using ${useDirectListGeneration ? 'direct list generation' : 'compatibility pipeline'} for list reconciliation`);
        let result;
        if (useDirectListGeneration) {
            const ingested = ingestOoxml(workingOoxml, { xmlDoc });
            const numberingContext = detectNumberingContext(sourceParagraphs[0]);
            result = await executeListGeneration({
                cleanText: cleanModifiedText,
                numberingContext,
                originalRunModel: ingested.runModel,
                originalText: ingested.acceptedText,
                generateRedlines,
                author,
                font: options.font || null,
                revisionIdAllocator,
                numberingService: new NumberingService()
            });
        } else {
            const pipeline = new ReconciliationPipeline({
                author,
                generateRedlines,
                revisionIdAllocator
            });
            result = await pipeline.execute(workingOoxml, sanitizedText, { xmlDoc });
        }

        if (result.error?.code === 'DIFF_TOKEN_LIMIT') {
            return finalize({ oxml: inputOoxml, hasChanges: false, status: 'error', error: result.error });
        }

        if (result.isValid && result.ooxml && result.ooxml !== workingOoxml) {
            const includeNumbering = result.includeNumbering === true;
            log(`[OxmlEngine] Wrapping list OOXML with numbering definitions, includeNumbering=${includeNumbering}`);
            const wrapped = wrapInDocumentFragment(result.ooxml, {
                includeNumbering,
                numberingXml: result.numberingXml,
                ...sourceNamespacesFromOoxml(inputOoxml)
            });
            log(`[OxmlEngine] ✅ Wrapped OOXML length: ${wrapped.length}`);
            return finalize({
                oxml: wrapped,
                hasChanges: true,
                ...(Array.isArray(result.warnings) ? { warnings: result.warnings } : {})
            });
        }
        return finalizeUnchanged();
    }

    recordRouteSelection(options, 'reconstruction');
    return finalize(applyReconstructionMode(
        xmlDoc,
        originalText,
        cleanModifiedText,
        serializer,
        author,
        formatHints,
        generateRedlines,
        {},
        options
    ));
    } catch (caught) {
        if (isDiffTokenLimitError(caught)) {
            return finalize({
                oxml: inputOoxml,
                hasChanges: false,
                status: 'error',
                error: { code: caught.code, message: caught.message }
            });
        }
        throw caught;
    }
}

function sourceMatchesListShape(paragraphs, listText) {
    const itemCount = String(listText).split(/\r?\n/).filter(line => line.trim()).length;
    return paragraphs.length === itemCount && paragraphs.every(paragraph => (
        // Current numPr only; a pPrChange snapshot does not make the source a list.
        getCurrentParagraphProperties(paragraph).numPr != null
    ));
}

function normalizeTargetText(text) {
    return String(text || '').replace(/[\t\n\u2011]/g, ' ').replace(/\s+/g, ' ').trim();
}

function textSpanVisibleText(span) {
    const node = span?.textElement;
    const localName = String(node?.localName || node?.nodeName || '').replace(/^.*:/, '');
    if (localName === 'tab') return '\t';
    if (localName === 'br' || localName === 'cr') return '\n';
    if (localName === 'noBreakHyphen') return '\u2011';
    return node?.textContent || '';
}

/**
 * Sanitizes AI response text by removing common prefixes.
 *
 * @param {string} text - AI response text
 * @returns {string}
 */
export function sanitizeAiResponse(text) {
    return String(text ?? '').replace(
        /^(?:Here is the redline:|Here is the text:|Sure, I can help:|Here's the updated text:)[ \t]*\r?\n/i,
        ''
    );
}

/**
 * Parses OOXML into a DOM document.
 *
 * @param {string} ooxmlString - OOXML text
 * @returns {Document}
 */
export function parseOoxml(ooxmlString) {
    return parseOoxmlSafe(ooxmlString, 'application/xml').doc;
}

/**
 * Serializes a DOM document to OOXML text.
 *
 * @param {Node} doc - XML document/node
 * @returns {string}
 */
export function serializeOoxml(doc) {
    return serializeXml(doc);
}
