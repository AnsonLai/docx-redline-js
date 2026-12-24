import { getDefaultAuthor } from '../adapters/config.js';
import {
    normalizeDocumentOperation,
    normalizeTargetDescriptor,
    resolveDocumentOperationAuthor,
    validateDocumentOperation
} from './document-operation-contract.js';
import { DocumentOperationSession } from './document-operation-session.js';
import { compileOperationBatch } from './operation-batch-compiler.js';
import {
    validateRevisionToken,
    computeDocumentPartsRevisionToken,
    areRevisionTokensEqual
} from './revision-token.js';
import {
    applyCommentToParagraphByExactText,
    applyFormattingToParagraphByExactText,
    applyHighlightToParagraphByExactText,
    applyParagraphFormatToParagraphByExactText,
    applyListFormatToParagraphByExactText,
    insertIntoRejectedDeletedText,
    restoreDeletedParagraphByExactText,
    resolveOperationSourceRange,
    applyToParagraphByExactText
} from './document-operation-mutations.js';
import { applyCommentReplyToParts } from './comment-replies.js';
import { anchorReplyInDocument, applyThreadResolutionToParts } from './comment-thread-parts.js';
import {
    deriveCapturedEntity,
    invalidateAffectedCaptures
} from './capture-engine.js';
import {
    createEmptyReceipt,
    reconcileReceiptsAgainstOutput
} from './receipt-collector.js';
import { validateRedlineOoxml } from '../core/redline-validation.js';
import { subtractValidationIssueMultiset, validationErrors } from '../core/validation-delta.js';
import { normalizeErrorWithRecovery } from './error-recovery.js';
import { describeFieldChanges } from './headers-footers.js';
import { extractCanonicalParagraphText } from '../core/paragraph-text.js';
import { buildLocalizedReplacementChange } from './localized-replacement-compiler.js';
import {
    buildRevisionFidelityError,
    createFidelityViews,
    resolveRevisionFidelityMode,
    revisionFidelityBaselineView,
    isPlainTextIntent,
    verifyAcceptIntent,
    verifyNumberingReferences,
    verifyRevisionFidelity,
    verifyNoCreatedRevisions,
    verifyNonTextContent,
    verifyUntrackedLocality
} from './revision-fidelity-verifier.js';

export function normalizeOperationError(error, context = {}) {
    return normalizeErrorWithRecovery(error, context);
}

/**
 * Validates and dispatches one structured operation against full document XML.
 * Result metadata is assembled here so every mutation path exposes the same
 * */
const FIELD_CHECKED_OPERATION_KINDS = new Set(['redline', 'rejected-insert']);
const RECEIPT_REVISION_NAMES = new Set(['ins', 'del', 'rPrChange', 'pPrChange', 'moveFrom', 'moveTo']);

function collectRevisionIds(root, into) {
    const nodes = [root, ...Array.from(root?.getElementsByTagName?.('*') || [])];
    for (const node of nodes) {
        if (node?.nodeType !== 1 || !RECEIPT_REVISION_NAMES.has(node.localName || String(node.nodeName).replace(/^.*:/, ''))) continue;
        const id = node.getAttribute('w:id');
        if (id) into.add(id);
    }
    return into;
}

/**
 * An operation that replaces a paragraph an earlier operation of the same batch already revised
 * (a same-author merge rebuilds the paragraph's revisions) removes that operation's revision ids.
 * The earlier receipts stop listing them, so receipt reconciliation describes the final document.
 */
function supersedeReplacedRevisions(session, removedNodes) {
    const collector = session.receiptCollector;
    if (!collector || !Array.isArray(removedNodes) || removedNodes.length === 0 || !session.document) return;
    const committed = collector.committedDocumentRevisionIds();
    if (committed.size === 0) return;
    const removed = new Set();
    for (const node of removedNodes) collectRevisionIds(node, removed);
    const candidates = [...removed].filter(id => committed.has(id));
    if (candidates.length === 0) return;
    const live = collectRevisionIds(session.document.documentElement, new Set());
    collector.supersedeRevisions(candidates.filter(id => !live.has(id)));
}

export async function applyOperationToDocumentXml(documentXml, op, author, runtimeContext = null, options = {}) {
    const operationIndex = typeof options._operationIndex === 'number' ? options._operationIndex : 1;
    const errorContext = {
        operationIndex,
        ...(typeof op?.operationId === 'string' ? { operationId: op.operationId } : {})
    };
    const validation = validateDocumentOperation(op);
    if (!validation.valid) {
        const authorUsed = resolveDocumentOperationAuthor(op, author, getDefaultAuthor());
        return {
            documentXml,
            hasChanges: false,
            status: 'error',
            error: normalizeOperationError(validation.error, errorContext),
            operationType: normalizeDocumentOperation(op).operationKind,
            authorUsed,
            receipt: createEmptyReceipt(operationIndex, op?.operationId, authorUsed, 'refused')
        };
    }

    let operation = validation.operation || normalizeDocumentOperation(op);
    const authorUsed = resolveDocumentOperationAuthor(operation, author, getDefaultAuthor());

    if (
        operation.operationKind !== 'comment_reply'
        && operation.operationKind !== 'comment_resolve'
        && operation.operationKind !== 'rejected-insert'
        && operation.operationKind !== 'restore'
        && (
            operation.targetDescriptor?.revisionView === 'rejected'
            || operation.targetEndDescriptor?.revisionView === 'rejected'
        )
    ) {
        return {
            documentXml,
            hasChanges: false,
            status: 'error',
            error: normalizeOperationError({
                code: 'UNSUPPORTED_REVISION_VIEW_MUTATION',
                message: 'Targeting rejected revision view for mutation is not supported yet.'
            }, errorContext),
            operationType: operation.operationKind,
            authorUsed,
            receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
        };
    }

    if (!options?._documentOperationSession && options?.expectedRevision) {
        const tokenValidation = validateRevisionToken(options.expectedRevision);
        if (!tokenValidation.valid) {
            return {
                documentXml,
                hasChanges: false,
                status: 'error',
                error: normalizeOperationError({
                    code: tokenValidation.error?.code || 'INVALID_REVISION_TOKEN',
                    message: tokenValidation.error?.message || 'Invalid revision token.'
                }, errorContext),
                operationType: operation.operationKind,
                authorUsed,
                receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
            };
        }
        if (options.expectedRevision.scope !== 'document-parts') {
            return {
                documentXml,
                hasChanges: false,
                status: 'error',
                error: normalizeOperationError({
                    code: 'REVISION_TOKEN_SCOPE_MISMATCH',
                    message: `Revision token scope mismatch: expected 'document-parts', got '${options.expectedRevision.scope}'.`
                }, errorContext),
                operationType: operation.operationKind,
                authorUsed,
                receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
            };
        }
        const currentToken = await computeDocumentPartsRevisionToken({
            documentXml,
            commentsXml: runtimeContext?.commentsXml || options.commentsXml,
            commentsExtendedXml: runtimeContext?.commentsExtendedXml || options.commentsExtendedXml,
            numberingXml: runtimeContext?.numberingXml || options.numberingXml,
            stylesXml: runtimeContext?.stylesXml || options.stylesXml
        }, options);
        if (!areRevisionTokensEqual(currentToken.value, options.expectedRevision.value)) {
            return {
                documentXml,
                hasChanges: false,
                status: 'error',
                error: normalizeOperationError({
                    code: 'REVISION_MISMATCH',
                    message: `Document revision mismatch: expected '${options.expectedRevision.value}', current is '${currentToken.value}'.`,
                    expectedRevision: options.expectedRevision,
                    currentRevision: currentToken
                }, errorContext),
                operationType: operation.operationKind,
                authorUsed,
                receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
            };
        }
    }

    const session = options?._documentOperationSession instanceof DocumentOperationSession
        ? options._documentOperationSession
        : new DocumentOperationSession(documentXml, options);
    if (!session.valid) {
        return {
            documentXml,
            hasChanges: false,
            status: 'error',
            error: normalizeOperationError(session.parseResult.error, errorContext),
            warnings: session.parseResult.warnings,
            operationType: operation.operationKind,
            authorUsed,
            receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
        };
    }

    if (
        Array.isArray(operation.replacements)
        || (operation.operationKind === 'restore' && op?.modified === undefined)
    ) {
        const compilation = compileOperationBatch(session.document, [op], {
            strictTargets: options.strictTargets !== false,
            onInfo: options.onInfo,
            onWarn: options.onWarn
        });
        const compilationError = compilation.bindings[0]?.error || compilation.conflicts[0] || null;
        if (compilationError) {
            return {
                documentXml,
                hasChanges: false,
                status: 'error',
                error: normalizeOperationError(compilationError, errorContext),
                operationType: operation.operationKind,
                authorUsed,
                receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
            };
        }
        const compiledValidation = validateDocumentOperation(compilation.compiledOperations[0]);
        if (!compiledValidation.valid) {
            return {
                documentXml,
                hasChanges: false,
                status: 'error',
                error: normalizeOperationError(compiledValidation.error, errorContext),
                operationType: operation.operationKind,
                authorUsed,
                receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
            };
        }
        session.sourceTargetRegistry = compilation.registry;
        operation = compiledValidation.operation;
    }

    if (Array.isArray(operation.replacements) && !operation._localizedReplacementCompilation) {
        // Uncompiled replacements would otherwise reach the mutation with no "modified" text and
        // delete the paragraph; never apply them without their compiled accepted-text intent.
        return {
            documentXml,
            hasChanges: false,
            status: 'error',
            error: normalizeOperationError({
                code: 'PATCH_ROUNDTRIP_MISMATCH',
                stage: 'validation',
                message: 'Localized replacements were not compiled against a batch-start paragraph target, so they were refused instead of applied.'
            }, errorContext),
            operationType: operation.operationKind,
            authorUsed,
            receipt: createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused')
        };
    }

    const resolutionCapture = {};
    let localizedChange = null;
    const savepoint = session.createSavepoint();
    // The previous verified operation's Reject All projection is this operation's baseline
    // while the live DOM is the one it was computed on (a restored savepoint swaps the DOM).
    // The memo is consumed here: any path that does not store a fresh one (an unverified commit, an
    // early return) leaves it empty, so a stale entry can never describe a mutated DOM. The before-state
    // entry is re-keyed to the savepoint clone, which is the live DOM again after a refusal restores it.
    const priorViews = session._fidelityViews?.document === session.document ? session._fidelityViews : null;
    session._fidelityViews = null;
    const beforeViews = { ...(priorViews || createFidelityViews(null)), document: savepoint.document };
    const afterViews = createFidelityViews(session.document);
    session.receiptCollector?.beginOperation(
        operationIndex,
        operation.operationId,
        authorUsed
    );
    const operationWarnings = Array.isArray(operation._compiledWarnings)
        ? [...operation._compiledWarnings]
        : [];
    const operationOptions = {
        ...options,
        ...(typeof operation.generateRedlines === 'boolean' ? { generateRedlines: operation.generateRedlines } : {}),
        ...(operation.existingRevisions ? { existingRevisions: operation.existingRevisions } : {}),
        structuredContent: typeof operation.structuredContent === 'boolean' ? operation.structuredContent : (options.structuredContent !== false),
        explicitStructuredContent: operation.structuredContent === true,
        plainTextContent: operation.structuredContent === false || (operation.structuredContent == null && options.structuredContent === false),
        ...(operation._localizedReplacementCompilation && operation.structuredContent !== true ? { literalTextEdit: true } : {}),
        pairReplacements: typeof operation.pairReplacements === 'boolean' ? operation.pairReplacements : (options.pairReplacements !== false),
        ...(operation.insertionAffinity ? { insertionAffinity: operation.insertionAffinity } : {}),
        ...(operation.listMarkers ? { listMarkers: operation.listMarkers } : {}),
        ...(operation.formattingRevisionPolicy ? { formattingRevisionPolicy: operation.formattingRevisionPolicy } : {}),
        ...(operation.operationKind === 'format' && Number.isInteger(operation.textOccurrence) ? { textOccurrence: operation.textOccurrence } : {}),
        targetDescriptor: operation.targetDescriptor,
        targetEndDescriptor: operation.targetEndDescriptor,
        _compiledSourceId: operation._compiledSourceId || null,
        _compiledSourceEndId: operation._compiledSourceEndId || null,
        ...(operation.operationKind === 'list-format' && operation.list?.continueFrom && typeof operation.list.continueFrom === 'object'
            ? {
                continueFromDescriptor: normalizeTargetDescriptor(operation.list.continueFrom, null, 'accepted'),
                _compiledContinueFromId: operation._compiledContinueFromId || null
            }
            : {}),
        _compiledResolvedBy: operation._compiledResolvedBy || null,
        _sourceTargetRegistry: session.sourceTargetRegistry || null,
        _resolutionCapture: resolutionCapture,
        _revisionIdAllocator: session.revisionIdAllocator,
        _documentOperationSession: session,
        _mutationLiveNodes: [],
        _mutationRemovedNodes: [],
        onInfo: (msg) => {
            if (typeof options?.onInfo === 'function') options.onInfo(msg);
        },
        onWarn: (msg) => {
            operationWarnings.push(String(msg));
            if (typeof options?.onWarn === 'function') options.onWarn(msg);
        }
    };

    // Resolve the target range before mutating, for the revision fidelity verifier: the exact accepted scope of an
    // accept-first range target, and the target of a plain-text redline's ACCEPT_INTENT check.
    const isRangeTarget = !!(operation.targetEndDescriptor || operation.targetEndRef);
    const earlyFidelityMode = resolveRevisionFidelityMode(options.verifyRevisionFidelity);
    const acceptFirstBaseline = revisionFidelityBaselineView(operationOptions.existingRevisions) === 'accepted';
    // An explicit deletion (a delete operation, an empty replacement) may remove footnote references and inline
    // objects; every other operation must keep them in Accept All (ACCEPT_NON_TEXT_CONTENT).
    const explicitlyDeletesContent = operation.operationKind === 'delete'
        || operation.modified === ''
        || (Array.isArray(operation.modified) && operation.modified.every(item => item === ''));
    const declaresAcceptIntent = operation.operationKind === 'redline'
        && operationOptions.generateRedlines !== false
        && !operation._localizedReplacementCompilation
        && operation.structuredContent !== true
        && isPlainTextIntent(operation.modified)
        && !/\r?\n/.test(String(operation.targetDescriptor?.exactText ?? operation.targetDescriptor?.text ?? (typeof operation.target === 'string' ? operation.target : '')));
    const sourceRange = earlyFidelityMode !== 'off' && session.document
        && ((isRangeTarget && acceptFirstBaseline) || declaresAcceptIntent)
        ? resolveOperationSourceRange(session.document, operation.target, operation.targetRef, operation.targetEndRef, runtimeContext, operationOptions)
        : null;
    const rangeEndIndex = sourceRange ? sourceRange.to : null;

    try {
        let result;
        if (operation.operationKind === 'comment_reply') {
            const existingCommentsXml = session.commentsXml || runtimeContext?.commentsXml || options.commentsXml;
            const existingExtendedXml = session.commentsExtendedXml || runtimeContext?.commentsExtendedXml || options.commentsExtendedXml;
            let commentId = typeof options.commentIdAllocator === 'function' ? options.commentIdAllocator() : null;
            if (commentId == null && existingCommentsXml) {
                const ids = [...existingCommentsXml.matchAll(/<(?:w:)?comment\b[^>]*\b(?:w:)?id=["'](\d+)["']/g)].map(match => Number(match[1]));
                commentId = (ids.length ? Math.max(...ids) : -1) + 1;
            }
            if (commentId == null) {
                result = { documentXml, hasChanges: false, status: 'error', error: { code: 'COMMENTS_PART_MISSING', message: 'A comment reply requires an existing comments part.' } };
            } else {
                result = applyCommentReplyToParts({
                    commentsXml: existingCommentsXml,
                    commentsExtendedXml: existingExtendedXml,
                    documentXml,
                    parentCommentId: operation.parentCommentId,
                    commentId,
                    commentContent: operation.commentContent,
                    author: authorUsed,
                    date: operation.date || new Date().toISOString()
                });
                result.documentXml = documentXml;
                if (result.status !== 'error' && result.hasChanges) {
                    // Word only shows a reply that has its own range/reference markers in the body.
                    if (!session.document || !anchorReplyInDocument(session.document, result.threadCommentIds, commentId)) {
                        result = { documentXml, hasChanges: false, status: 'error', error: { code: 'PARENT_ANCHOR_NOT_FOUND', message: `Comment '${operation.parentCommentId}' has no anchor in the document body, so a reply cannot be placed.` } };
                    } else if (session.receiptCollector) {
                        session.receiptCollector.recordComment(commentId);
                    }
                }
            }
        } else if (operation.operationKind === 'comment_resolve') {
            const resolution = applyThreadResolutionToParts({
                commentsXml: session.commentsXml || runtimeContext?.commentsXml || options.commentsXml,
                commentsExtendedXml: session.commentsExtendedXml || runtimeContext?.commentsExtendedXml || options.commentsExtendedXml,
                commentId: operation.commentId,
                resolved: operation.resolved !== false
            });
            result = resolution.status === 'error'
                ? { documentXml, hasChanges: false, status: 'error', error: resolution.error }
                : {
                    documentXml,
                    hasChanges: resolution.hasChanges,
                    ...(resolution.commentsXml ? { commentsXml: resolution.commentsXml, commentsXmlMode: 'replace' } : {}),
                    ...(resolution.commentsExtendedXml ? { commentsExtendedXml: resolution.commentsExtendedXml, commentsExtendedXmlMode: 'replace' } : {}),
                    resolved: resolution.resolved,
                    threadRootId: resolution.threadRootId,
                    commentIds: resolution.commentIds
                };
        } else if (operation.operationKind === 'highlight') {
            result = await applyHighlightToParagraphByExactText(
                documentXml,
                operation.target,
                operation.textToHighlight,
                operation.color,
                authorUsed,
                operation.targetRef,
                runtimeContext,
                operationOptions
            );
        } else if (operation.operationKind === 'comment') {
            result = await applyCommentToParagraphByExactText(
                documentXml,
                operation.target,
                operation.textToComment,
                operation.commentContent,
                authorUsed,
                operation.targetRef,
                runtimeContext,
                operationOptions
            );
        } else if (operation.operationKind === 'format') {
            result = await applyFormattingToParagraphByExactText(
                documentXml,
                operation.target,
                operation.textToFormat,
                operation.properties,
                authorUsed,
                operation.targetRef,
                runtimeContext,
                operationOptions
            );
        } else if (operation.operationKind === 'paragraph-format') {
            result = await applyParagraphFormatToParagraphByExactText(
                documentXml,
                operation.target,
                operation.properties,
                authorUsed,
                operation.targetRef,
                runtimeContext,
                operationOptions
            );
        } else if (operation.operationKind === 'list-format') {
            result = await applyListFormatToParagraphByExactText(
                documentXml,
                operation.target,
                operation.list,
                authorUsed,
                operation.targetRef,
                operation.targetEndRef,
                runtimeContext,
                operationOptions
            );
        } else if (operation.operationKind === 'rejected-insert') {
            result = await insertIntoRejectedDeletedText(
                documentXml,
                operation.target,
                operation.anchor,
                operation.modified,
                authorUsed,
                operation.targetRef,
                runtimeContext,
                operationOptions
            );
        } else if (operation.operationKind === 'restore') {
            result = await restoreDeletedParagraphByExactText(
                documentXml,
                operation.target,
                operation.modified,
                authorUsed,
                operation.targetRef,
                operation.targetEndRef,
                runtimeContext,
                operationOptions
            );
        } else {
            result = await applyToParagraphByExactText(
                documentXml,
                operation.target,
                operation.modified,
                authorUsed,
                operation.targetRef,
                operation.targetEndRef,
                runtimeContext,
                operationOptions
            );
        }
        if (
            (operation.operationKind === 'comment' || operation.operationKind === 'comment_reply')
            && result?.hasChanges !== true
            && result?.status !== 'error'
            && !result?.error
        ) {
            result = {
                ...result,
                status: 'error',
                error: {
                    code: 'COMMENT_NOT_APPLIED',
                    message: 'The comment operation completed without placing a comment.'
                }
            };
        }
        if (operationWarnings.length > 0 && result) {
            const merged = Array.from(new Set([
                ...(Array.isArray(result.warnings) ? result.warnings : []),
                ...operationWarnings
            ]));
            result.warnings = merged;
        }
        const isError = result?.status === 'error' || !!result?.error;
        let operationReceipt = null;
        if (isError || result?.hasChanges !== true) {
            session.restoreSavepoint(savepoint);
            const disposition = isError ? 'refused' : 'no_change';
            operationReceipt = createEmptyReceipt(
                operationIndex,
                operation.operationId,
                authorUsed,
                disposition
            );
            if (Array.isArray(result?.warnings)) {
                for (const w of result.warnings) {
                    operationReceipt.warnings.push(String(w));
                }
            }
        } else {
            const beforeValidation = validateRedlineOoxml(savepoint.document);
            const afterValidation = validateRedlineOoxml(session.document);
            const generatedIssues = subtractValidationIssueMultiset(afterValidation.issues, beforeValidation.issues);
            const generatedErrors = validationErrors(generatedIssues);
            if (generatedErrors.length > 0) {
                session.restoreSavepoint(savepoint);
                operationReceipt = createEmptyReceipt(
                    operationIndex,
                    operation.operationId,
                    authorUsed,
                    'refused'
                );
                const codes = [...new Set(generatedErrors.map(issue => issue.code))].join(', ');
                return {
                    documentXml,
                    hasChanges: false,
                    status: 'error',
                    error: normalizeOperationError({
                        code: 'GENERATED_OOXML_INVALID',
                        stage: 'validation',
                        message: `Operation introduced invalid OOXML (${codes}).`,
                        generatedIssues: generatedErrors
                    }, errorContext),
                    operationType: operation.operationKind,
                    authorUsed,
                    receipt: operationReceipt,
                    ...resolutionCapture
                };
            }
            if (operation._localizedReplacementCompilation && operation.structuredContent !== true) {
                // Accept-view intent: the target's accepted text must be exactly the compiled
                // text, whatever path produced it. A tracked whole-paragraph deletion rejects
                // back to the source, so the Reject All verifier alone cannot see it. Structured (Markdown)
                // replacement text legitimately differs from its literal accepted text, so it is exempt.
                let intentText = null;
                if (operation.operationKind === 'restore') {
                    const restored = operationOptions._mutationLiveNodes.find(node => node?.localName === 'p');
                    if (restored) intentText = extractCanonicalParagraphText(restored, { revisionView: 'accepted' });
                } else if (operation._compiledSourceId && session.sourceTargetRegistry) {
                    const live = session.sourceTargetRegistry.previewSuccessor(
                        operation._compiledSourceId,
                        operationOptions._mutationRemovedNodes,
                        operationOptions._mutationLiveNodes
                    );
                    if (live) intentText = extractCanonicalParagraphText(live, { revisionView: 'accepted' });
                }
                if (intentText !== operation._localizedReplacementCompilation.desiredText) {
                    session.restoreSavepoint(savepoint);
                    const message = 'The localized replacement did not produce the compiled accepted text, so it was refused before commit to avoid losing content. Re-extract the paragraph and retry with its current text.';
                    const refusedReceipt = createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused');
                    refusedReceipt.warnings.push(message);
                    return {
                        documentXml,
                        hasChanges: false,
                        status: 'error',
                        error: normalizeOperationError({ code: 'PATCH_ROUNDTRIP_MISMATCH', stage: 'validation', message }, errorContext),
                        warnings: [message],
                        operationType: operation.operationKind,
                        authorUsed,
                        receipt: refusedReceipt,
                        ...resolutionCapture
                    };
                }
            }
            const fidelityMode = resolveRevisionFidelityMode(options.verifyRevisionFidelity);
            const singleTargetPosition = !operation.targetEndDescriptor && !operation.targetEndRef
                ? resolutionCapture.resolvedTarget?.index
                : null;
            const fidelity = fidelityMode === 'off' ? null
                : (operationOptions.generateRedlines !== false ? 'tracked' : (Number.isInteger(singleTargetPosition) ? 'untracked' : null));
            if (fidelity === 'tracked') {
                const baselineView = revisionFidelityBaselineView(operationOptions.existingRevisions);
                // Accept-first policies accept revisions in the resolved target only. A range target uses the
                // end resolved before mutation; if that could not be resolved the verifier falls back to its
                // weaker region heuristic.
                const targetPosition = resolutionCapture.resolvedTarget?.index;
                const acceptedScope = !Number.isInteger(targetPosition) ? null
                    : !isRangeTarget ? { from: targetPosition - 1, to: targetPosition - 1 }
                    : (Number.isInteger(rangeEndIndex) && rangeEndIndex >= targetPosition - 1
                        ? { from: targetPosition - 1, to: rangeEndIndex }
                        : null);
                const fidelity = verifyRevisionFidelity({
                    before: savepoint.document,
                    after: session.document,
                    baselineView,
                    acceptedScope,
                    beforeViews,
                    afterViews
                });
                const numbering = verifyNumberingReferences({
                    before: savepoint.document,
                    after: session.document,
                    numberingXmls: [runtimeContext?.numberingXml || options.numberingXml, ...(session.numberingXmlParts || []), result.numberingXml],
                    beforeViews,
                    afterViews
                });
                if (!numbering.ok) {
                    fidelity.ok = false;
                    fidelity.violations = [...(fidelity.violations || []), ...numbering.violations];
                }
                if (declaresAcceptIntent && sourceRange) {
                    const intent = verifyAcceptIntent({ before: savepoint.document, after: session.document, range: sourceRange, modified: operation.modified, beforeViews, afterViews });
                    if (!intent.ok) {
                        fidelity.ok = false;
                        fidelity.violations = [...(fidelity.violations || []), ...intent.violations];
                    }
                }
                if (!explicitlyDeletesContent) {
                    const nonText = verifyNonTextContent({ before: savepoint.document, after: session.document });
                    if (!nonText.ok) {
                        fidelity.ok = false;
                        fidelity.violations = [...(fidelity.violations || []), ...nonText.violations];
                    }
                }
                if (!fidelity.ok) {
                    const fidelityError = buildRevisionFidelityError(fidelity.violations, { mode: fidelityMode, baselineView });
                    const logLine = `${fidelityError.code} (operation ${operationIndex}${operation.operationId ? ` "${operation.operationId}"` : ''}): ${fidelityError.message}`;
                    if (typeof options?.onWarn === 'function') options.onWarn(logLine);
                    if (fidelityMode === 'enforce') {
                        session.restoreSavepoint(savepoint);
                        session._fidelityViews = beforeViews;
                        const refusedReceipt = createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused');
                        refusedReceipt.warnings.push(logLine);
                        return {
                            documentXml,
                            hasChanges: false,
                            status: 'error',
                            error: normalizeOperationError(fidelityError, errorContext),
                            warnings: [logLine],
                            operationType: operation.operationKind,
                            authorUsed,
                            receipt: refusedReceipt,
                            ...resolutionCapture
                        };
                    }
                    result.warnings = [...(Array.isArray(result.warnings) ? result.warnings : []), logLine];
                    result.revisionFidelityViolations = fidelity.violations;
                }
            } else {
                let locality = fidelity === 'untracked'
                    ? verifyUntrackedLocality({ before: savepoint.document, after: session.document, targetSourceIndex: singleTargetPosition - 1, beforeViews, afterViews })
                    : { ok: true };
                if (locality.ok && fidelityMode !== 'off' && operationOptions.generateRedlines === false) {
                    locality = verifyNoCreatedRevisions({ before: savepoint.document, after: session.document, beforeViews, afterViews });
                }
                if (locality.ok && fidelityMode !== 'off' && !explicitlyDeletesContent) {
                    locality = verifyNonTextContent({ before: savepoint.document, after: session.document });
                }
                if (!locality.ok) {
                    const fidelityError = buildRevisionFidelityError(locality.violations, { mode: fidelityMode });
                    const logLine = `${fidelityError.code} (operation ${operationIndex}${operation.operationId ? ` "${operation.operationId}"` : ''}): ${fidelityError.message}`;
                    if (typeof options?.onWarn === 'function') options.onWarn(logLine);
                    if (fidelityMode === 'enforce') {
                        session.restoreSavepoint(savepoint);
                        session._fidelityViews = beforeViews;
                        const refusedReceipt = createEmptyReceipt(operationIndex, operation.operationId, authorUsed, 'refused');
                        refusedReceipt.warnings.push(logLine);
                        return {
                            documentXml,
                            hasChanges: false,
                            status: 'error',
                            error: normalizeOperationError(fidelityError, errorContext),
                            warnings: [logLine],
                            operationType: operation.operationKind,
                            authorUsed,
                            receipt: refusedReceipt,
                            ...resolutionCapture
                        };
                    }
                    result.warnings = [...(Array.isArray(result.warnings) ? result.warnings : []), logLine];
                    result.revisionFidelityViolations = locality.violations;
                }
            }
            if (FIELD_CHECKED_OPERATION_KINDS.has(operation.operationKind)) {
                // Warn only: deleting a clause that holds a cross-reference is an ordinary edit.
                const changedFields = describeFieldChanges(savepoint.document, session.document, { allowRemoval: explicitlyDeletesContent });
                if (changedFields.length > 0) {
                    const fieldWarning = `FIELD_CHANGED (operation ${operationIndex}${operation.operationId ? ` "${operation.operationId}"` : ''}): the edit changed or removed part of a Word field (${changedFields.join(', ')}). Word recomputes fields, so the accepted text may differ from the requested text. Edit the text around the field, or open the result in Word and check it.`;
                    if (typeof options?.onWarn === 'function') options.onWarn(fieldWarning);
                    result.warnings = [...(Array.isArray(result.warnings) ? result.warnings : []), fieldWarning];
                }
            }
            // Both verified branches leave the after-state's projections as the next operation's baseline.
            if (fidelity === 'tracked' || fidelity === 'untracked') session._fidelityViews = afterViews;
            session.markMutationCommitted(true);
            if (operation._compiledSourceId && session.sourceTargetRegistry) {
                session.sourceTargetRegistry.commitMutation(
                    operation._compiledSourceId,
                    operationOptions._mutationRemovedNodes,
                    operationOptions._mutationLiveNodes,
                    operationIndex
                );
            }
            if (operation._localizedReplacementCompilation) {
                let outputText = null;
                if (operation.operationKind === 'restore') {
                    const restoredParagraph = operationOptions._mutationLiveNodes.find(node => node?.localName === 'p');
                    if (restoredParagraph) {
                        outputText = extractCanonicalParagraphText(restoredParagraph, {
                            revisionView: 'accepted'
                        });
                    }
                } else if (operation._compiledSourceId && session.sourceTargetRegistry) {
                    const bound = session.sourceTargetRegistry.resolve(
                        operation._compiledSourceId,
                        session.document
                    );
                    if (bound.paragraph) {
                        outputText = extractCanonicalParagraphText(bound.paragraph, {
                            revisionView: 'accepted'
                        });
                    }
                }
                localizedChange = buildLocalizedReplacementChange(
                    operation._localizedReplacementCompilation,
                    outputText,
                    resolutionCapture.resolvedTarget || {},
                    operation._speculativeContext || null
                );
            }
            if (operation.captureKey && session.captureTable) {
                session.captureTable.set(
                    operation.captureKey,
                    deriveCapturedEntity(session, operation, operationOptions._mutationLiveNodes)
                );
            }
            if (operationOptions._mutationRemovedNodes?.length > 0 && session.captureTable) {
                invalidateAffectedCaptures(session.captureTable, operationOptions._mutationRemovedNodes);
            }
            if (resolutionCapture.resolvedTarget) {
                session.receiptCollector?.recordAffectedTarget(resolutionCapture.resolvedTarget);
            }
            if (Array.isArray(result.warnings)) {
                for (const w of result.warnings) {
                    session.receiptCollector?.recordWarning(w);
                }
            }
            supersedeReplacedRevisions(session, operationOptions._mutationRemovedNodes);
            operationReceipt = session.receiptCollector?.commitOperation('applied');
            result.documentXml = session.deferSerialization
                ? session.currentDocumentXml
                : session.serializeCurrent();

            if (!session.deferSerialization && operationReceipt) {
                const reconciliation = reconcileReceiptsAgainstOutput({
                    documentXml: result.documentXml,
                    commentsXml: result.commentsXml || null,
                    numberingXml: result.numberingXml || null
                }, [operationReceipt]);
                if (!reconciliation.valid) {
                    session.restoreSavepoint(savepoint);
                    operationReceipt.finalDisposition = 'rolled_back';
                    operationReceipt.committed = false;
                    return {
                        documentXml,
                        hasChanges: false,
                        status: 'error',
                        error: normalizeOperationError(reconciliation.error, errorContext),
                        warnings: [reconciliation.error.message],
                        operationType: operation.operationKind,
                        authorUsed,
                        receipt: operationReceipt,
                        ...resolutionCapture
                    };
                }
            }
        }
        if (result?.error) result.error = normalizeOperationError(result.error, errorContext);
        return {
            ...result,
            operationType: operation.operationKind,
            authorUsed,
            receipt: operationReceipt,
            ...(localizedChange ? { change: localizedChange } : {}),
            ...resolutionCapture
        };
    } catch (error) {
        session.restoreSavepoint(savepoint);
        const normalizedError = normalizeOperationError(error, errorContext);
        const operationReceipt = createEmptyReceipt(
            operationIndex,
            operation.operationId,
            authorUsed,
            'refused'
        );
        operationReceipt.warnings.push(normalizedError.message);
        return {
            documentXml,
            hasChanges: false,
            status: 'error',
            error: normalizedError,
            warnings: [normalizedError.message],
            operationType: operation.operationKind,
            authorUsed,
            receipt: operationReceipt,
            ...resolutionCapture
        };
    }
}
