/**
 * Read-only preflight for document operation batches.
 */

import { parseOoxmlSafe } from '../adapters/xml-adapter.js';
import { getDefaultAuthor } from '../adapters/config.js';
import { containsTrackedChanges, getForeignFormattingOnlyRevisions, getTrackedChangeAuthors, hasUnattributedTrackedChange, resolveExistingRevisionsPolicy } from '../core/word-xml.js';
import { NS_W } from '../core/types.js';
import { extractCanonicalParagraphText } from '../core/paragraph-text.js';
import {
    getParagraphRestorationRefusal,
    inspectForeignDeletedParagraphTarget
} from '../core/paragraph-revision-safety.js';
import {
    buildParagraphMetadataIndex,
    createParagraphFingerprint,
    findContainingWordElement,
    getDocumentParagraphNodes,
    getParagraphId,
    normalizeWhitespaceForTargeting,
    resolveParagraphRangeByRefs,
    resolveTargetParagraph,
    validateParagraphBoundaryMutation
} from '../core/paragraph-targeting.js';
import { createParagraphTextIndex, resolveTextInParagraphIndex } from './comment-locator.js';
import {
    isExistingRevisionsPolicy,
    normalizeDocumentOperation,
    resolveDocumentOperationAuthor,
    validateDocumentOperation
} from './document-operation-contract.js';
import { buildOperationDependencyPlan } from './batch-operation-orchestrator.js';
import { compileOperationBatch } from './operation-batch-compiler.js';
import { normalizeErrorWithRecovery } from './error-recovery.js';

function normalizedError(error, context = {}) {
    return normalizeErrorWithRecovery(error, context);
}

function operationNeedsNumbering(operation) {
    if (operation.operationKind === 'list-format') return true;
    if (operation.operationKind !== 'redline' || typeof operation.modified !== 'string') return false;
    return operation.modified.split(/\r?\n/).some(line => /^\s*(?:[-+*]|\d+[.)])\s+/.test(line));
}

function targetMetadata(xmlDoc, paragraph, resolvedBy, suppliedText, paragraphMetadataIndex = null, revisionView = 'accepted') {
    const cached = paragraphMetadataIndex?.byParagraph?.get(paragraph) || null;
    const paragraphs = cached ? null : getDocumentParagraphNodes(xmlDoc);
    const actualText = cached?.text ?? extractCanonicalParagraphText(paragraph, { revisionView });
    const normalizedSupplied = normalizeWhitespaceForTargeting(suppliedText || '');
    const normalizedActual = normalizeWhitespaceForTargeting(actualText);
    return {
        resolvedBy,
        resolvedTarget: {
            index: cached?.index ?? paragraphs.indexOf(paragraph) + 1,
            paragraphId: cached?.paragraphId ?? getParagraphId(paragraph),
            text: actualText,
            fingerprint: cached?.fingerprint ?? createParagraphFingerprint(paragraph, { text: actualText, revisionView }),
            inTable: cached?.inTable ?? !!findContainingWordElement(paragraph, 'tbl'),
            revisionView
        },
        matchDiagnostics: {
            exactTextMatch: typeof suppliedText === 'string' && suppliedText === actualText,
            normalizedTextMatch: !!normalizedSupplied && normalizedSupplied === normalizedActual,
            suppliedText: suppliedText || '',
            actualText,
            revisionView
        }
    };
}

function getCommentIdsInParagraph(paragraph) {
    const ids = new Set();
    for (const localName of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
        for (const node of Array.from(paragraph?.getElementsByTagNameNS?.('*', localName) || [])) {
            const id = node.getAttribute('w:id') || node.getAttribute('id');
            if (id !== '') ids.add(id);
        }
    }
    return Array.from(ids).sort((a, b) => Number(a) - Number(b) || a.localeCompare(b));
}

export function preflightOperations(documentXml, operations, author, options = {}) {
    if (options.existingRevisions != null && !isExistingRevisionsPolicy(options.existingRevisions)) {
        return {
            valid: false,
            status: 'error',
            error: normalizedError({
                code: 'INVALID_OPERATION',
                message: `Unsupported existingRevisions policy: "${String(options.existingRevisions)}".`
            }),
            results: [],
            conflicts: [],
            authorsUsed: [],
            requiredArtifacts: { comments: false, numbering: false }
        };
    }
    const parsed = parseOoxmlSafe(documentXml, 'application/xml');
    if (parsed.error || !parsed.doc) {
        return {
            valid: false,
            status: 'error',
            error: normalizedError(parsed.error),
            results: [],
            conflicts: [],
            authorsUsed: [],
            requiredArtifacts: { comments: false, numbering: false }
        };
    }

    const xmlDoc = parsed.doc;
    const metadataIndices = {
        accepted: buildParagraphMetadataIndex(xmlDoc, { revisionView: 'accepted' }),
        rejected: null
    };
    const sourceOperations = Array.isArray(operations) ? operations : [];
    const batchCompilation = compileOperationBatch(xmlDoc, sourceOperations, {
        strictTargets: options.strictTargets !== false,
        onInfo: options.onInfo,
        onWarn: options.onWarn
    });
    const dependencyPlan = buildOperationDependencyPlan(batchCompilation.compiledOperations);
    if (!dependencyPlan.valid) {
        return {
            valid: false,
            status: 'error',
            error: normalizedError(dependencyPlan.error),
            results: [],
            conflicts: [],
            authorsUsed: [],
            requiredArtifacts: { comments: false, numbering: false }
        };
    }
    const strictTargets = options.strictTargets !== false;
    const results = [];
    const authorsUsed = new Set();
    let commentsRequired = false;
    let numberingRequired = false;

    for (let index = 0; index < sourceOperations.length; index++) {
        const sourceOperation = sourceOperations[index];
        const compiledBinding = batchCompilation.bindings[index];
        const compiledOperation = batchCompilation.compiledOperations[index];
        const operationInput = !compiledBinding?.error && compiledOperation?._localizedReplacementCompilation
            ? compiledOperation
            : sourceOperation;
        const validation = validateDocumentOperation(operationInput);
        const fallbackOperation = normalizeDocumentOperation(sourceOperation);
        const operation = validation.operation || fallbackOperation;
        const authorUsed = resolveDocumentOperationAuthor(operation, author, getDefaultAuthor());
        authorsUsed.add(authorUsed);

        if (!validation.valid) {
            results.push({
                index: index + 1,
                type: sourceOperation?.type || 'redline',
                operationType: operation.operationKind,
                status: 'error',
                authorUsed,
                error: validation.error
            });
            continue;
        }

        commentsRequired = commentsRequired || operation.operationKind === 'comment' || operation.operationKind === 'comment_reply';
        numberingRequired = numberingRequired || operationNeedsNumbering(operation);

        if (operation.operationKind === 'comment_resolve') {
            const commentId = String(operation.commentId);
            results.push(options._existingCommentDetails?.[commentId] ? {
                index: index + 1, type: sourceOperation.type, operationType: operation.operationKind,
                status: 'ready', authorUsed, resolvedBy: 'comment_id', commentId
            } : {
                index: index + 1, type: sourceOperation.type, operationType: operation.operationKind,
                status: 'error', authorUsed,
                error: { code: 'COMMENT_NOT_FOUND', message: `Comment '${commentId}' was not found.` }
            });
            continue;
        }

        if (operation.operationKind === 'comment_reply') {
            const parentId = String(operation.parentCommentId);
            const parent = options._existingCommentDetails?.[parentId];
            results.push(parent ? {
                index: index + 1, type: sourceOperation.type, operationType: operation.operationKind,
                status: 'ready', authorUsed, resolvedBy: 'parent_comment', parentCommentId: parentId
            } : {
                index: index + 1, type: sourceOperation.type, operationType: operation.operationKind,
                status: 'error', authorUsed,
                error: { code: 'PARENT_COMMENT_NOT_FOUND', message: `Parent comment '${parentId}' was not found.` }
            });
            continue;
        }

        if (operation.targetDescriptor?.captureRef) {
            results.push({
                index: index + 1,
                type: sourceOperation?.type || 'redline',
                operationType: operation.operationKind,
                status: 'deferred',
                authorUsed,
                resolvedBy: 'capture',
                captureRef: operation.targetDescriptor.captureRef,
                ...(operation.targetDescriptor.select ? { select: operation.targetDescriptor.select } : {})
            });
            continue;
        }

        if (compiledBinding?.error) {
            results.push({
                index: index + 1,
                type: sourceOperation?.type || 'redline',
                operationType: operation.operationKind,
                status: 'error',
                authorUsed,
                error: compiledBinding.error
            });
            continue;
        }
        if (compiledBinding?.createdByOperation) {
            results.push({
                index: index + 1,
                type: sourceOperation?.type || 'redline',
                operationType: operation.operationKind,
                status: 'deferred',
                authorUsed,
                resolvedBy: 'created_content_dependency',
                captureRef: compiledBinding.captureRef,
                select: operation.targetDescriptor.text,
                createdByOperation: compiledBinding.createdByOperation
            });
            continue;
        }

        const targetView = operation.targetDescriptor?.revisionView === 'rejected' ? 'rejected' : 'accepted';
        let currentMetadataIndex = targetView === 'rejected'
            ? (metadataIndices.rejected || (metadataIndices.rejected = buildParagraphMetadataIndex(xmlDoc, { revisionView: 'rejected' })))
            : metadataIndices.accepted;

        try {
            let resolved;
            if (compiledBinding.dynamic) {
                resolved = resolveTargetParagraph(xmlDoc, {
                    targetText: operation.target,
                    targetRef: operation.targetRef,
                    targetDescriptor: operation.targetDescriptor,
                    opType: operation.operationKind,
                    strictAmbiguity: strictTargets,
                    paragraphMetadataIndex: currentMetadataIndex,
                    metadataIndices,
                    onInfo: options.onInfo,
                    onWarn: options.onWarn
                });
            } else {
                const bound = batchCompilation.registry.resolve(compiledBinding.sourceIds[0], xmlDoc);
                if (bound.error) throw Object.assign(new Error(bound.error.message), bound.error);
                resolved = {
                    paragraph: bound.paragraph,
                    resolvedBy: compiledBinding.resolvedBy,
                    warnings: compiledBinding.warnings
                };
            }
            const paragraph = resolved.paragraph;
            const metadata = targetMetadata(xmlDoc, paragraph, resolved.resolvedBy, operation.target, currentMetadataIndex, targetView);
            const paragraphText = metadata.resolvedTarget.text;
            const anchor = operation.operationKind === 'comment'
                ? (operation.textToComment || paragraphText)
                : (operation.operationKind === 'highlight'
                    ? operation.textToHighlight
                    : (operation.operationKind === 'format' ? operation.textToFormat : null));
            const anchorResolution = operation.operationKind === 'comment' && anchor != null
                ? resolveTextInParagraphIndex(createParagraphTextIndex(paragraph, { revisionView: targetView }), anchor)
                : null;
            const anchorFound = anchor == null
                || (anchorResolution ? anchorResolution.found : paragraphText.includes(anchor));
            // The paragraphs from the target through targetEnd (just the target without one); null when the
            // end does not resolve after the start.
            const rangeParagraphs = opType => {
                if (operation.targetEndRef) {
                    return resolveParagraphRangeByRefs(xmlDoc, operation.targetRef, operation.targetEndRef, {
                        opType,
                        targetRefSnapshot: options.targetRefSnapshot || null,
                        onInfo: options.onInfo,
                        onWarn: options.onWarn
                    });
                }
                if (!operation.targetEndDescriptor) return [paragraph];
                const endResolved = resolveTargetParagraph(xmlDoc, {
                    targetText: operation.targetEndDescriptor.text,
                    targetRef: operation.targetEndDescriptor.index,
                    targetDescriptor: operation.targetEndDescriptor,
                    opType,
                    strictAmbiguity: strictTargets,
                    paragraphMetadataIndex: currentMetadataIndex,
                    metadataIndices,
                    onInfo: options.onInfo,
                    onWarn: options.onWarn
                });
                const allParagraphs = getDocumentParagraphNodes(xmlDoc);
                const startIndex = allParagraphs.indexOf(paragraph);
                const endIndex = allParagraphs.indexOf(endResolved?.paragraph);
                return startIndex >= 0 && endIndex >= startIndex
                    ? allParagraphs.slice(startIndex, endIndex + 1)
                    : null;
            };
            const hasRevisions = containsTrackedChanges(paragraph);
            const requestedPolicy = operation.existingRevisions || options.existingRevisions || 'merge-same-author';
            const existingPolicy = resolveExistingRevisionsPolicy(requestedPolicy,
                requestedPolicy === 'auto' && operation.operationKind === 'redline' && (operation.targetEndRef || operation.targetEndDescriptor)
                    ? (rangeParagraphs('redline') || paragraph)
                    : paragraph,
                authorUsed);
            const deletingWholeParagraph = operation.operationKind === 'redline' && operation.modified === '';
            const commentIds = deletingWholeParagraph ? getCommentIdsInParagraph(paragraph) : [];

            let error = null;
            if (operation.operationKind === 'restore') {
                const restorationParagraphs = rangeParagraphs('restore');
                const replacements = Array.isArray(operation.modified) ? operation.modified : [operation.modified];
                if (!restorationParagraphs || restorationParagraphs[0] !== paragraph || replacements.length !== restorationParagraphs.length) {
                    error = {
                        code: 'RESTORATION_COUNT_MISMATCH',
                        message: 'Restoration requires one replacement for every paragraph in a contiguous resolved range.'
                    };
                } else {
                    for (const restorationParagraph of restorationParagraphs) {
                        const structuralRefusal = getParagraphRestorationRefusal(restorationParagraph);
                        if (structuralRefusal?.code === 'UNSUPPORTED_MOVE_REVISION') {
                            error = structuralRefusal;
                            break;
                        }
                        const state = inspectForeignDeletedParagraphTarget(restorationParagraph, authorUsed);
                        const refusal = state.matches
                            ? (structuralRefusal || getParagraphRestorationRefusal(restorationParagraph))
                            : null;
                        if (!state.matches) {
                            error = {
                                code: 'RESTORATION_STATE_REQUIRED',
                                message: 'Explicit restoration requires a foreign paragraph-mark deletion with every pre-existing content node deleted.',
                                ...(state.ownerAuthor ? { ownerAuthor: state.ownerAuthor } : {})
                            };
                            break;
                        }
                        if (refusal) {
                            error = refusal;
                            break;
                        }
                    }
                }
            } else if (!anchorFound) {
                error = anchorResolution?.error || {
                    code: 'ANCHOR_NOT_FOUND',
                    message: `Anchor text was not found in target paragraph: "${anchor}".`
                };
            } else if (commentIds.length > 0) {
                const comments = commentIds
                    .map(id => options._existingCommentDetails?.[id])
                    .filter(Boolean);
                error = {
                    code: 'COMMENTED_CONTENT_DELETE',
                    message: 'Refusing to delete a paragraph with existing comments. Resolve or explicitly remove the comments before deleting the paragraph.',
                    commentIds,
                    ...(comments.length > 0 ? { comments } : {})
                };
            } else if (
                operation.operationKind === 'redline'
                && hasRevisions
                && existingPolicy !== 'accept-all-first'
                && existingPolicy !== 'accept-all-first-keep-normalized'
            ) {
                if (existingPolicy === 'merge-same-author' || existingPolicy === 'slice-cross-author') {
                    const authors = getTrackedChangeAuthors(paragraph);
                    const opAuthor = String(authorUsed || '').trim().toLowerCase();
                    const allSame = authors.length > 0
                        && !hasUnattributedTrackedChange(paragraph)
                        && authors.every(a => a.trim().toLowerCase() === opAuthor);
                    if (!allSame && existingPolicy === 'merge-same-author'
                        && getForeignFormattingOnlyRevisions(paragraph, authorUsed).length === 0) {
                        error = {
                            code: 'EXISTING_REVISIONS',
                            message: `Target paragraph contains tracked changes from another author (${[...authors, ...(hasUnattributedTrackedChange(paragraph) ? ['unattributed'] : [])].join(', ')}). Use existingRevisions: "slice-cross-author" for a surgical edit that preserves reviewer history; accepting or rejecting revisions requires separate authorization.`,
                            revisionAuthors: authors,
                            currentPolicy: existingPolicy
                        };
                    } else if (allSame) {
                        const mergeCommentIds = getCommentIdsInParagraph(paragraph);
                        if (mergeCommentIds.length > 0) {
                            const comments = mergeCommentIds
                                .map(id => options._existingCommentDetails?.[id])
                                .filter(Boolean);
                            error = {
                                code: 'COMMENTED_CONTENT_MERGE',
                                message: 'Refusing to merge existing revisions in commented content because reverting the prior revisions could remove or orphan comment anchors.',
                                commentIds: mergeCommentIds,
                                ...(comments.length > 0 ? { comments } : {})
                            };
                        }
                    } else {
                        const hasMove = paragraph.getElementsByTagNameNS(NS_W, 'moveFrom').length > 0
                            || paragraph.getElementsByTagNameNS(NS_W, 'moveTo').length > 0;
                        if (hasMove) {
                            error = {
                                code: 'UNSAFE_REVISION_NESTING',
                                message: 'Cross-author slicing does not support pending move revisions.'
                            };
                        }
                    }
                } else {
                    const hasDel = paragraph.getElementsByTagNameNS(NS_W, 'del').length > 0;
                    const hasMove = paragraph.getElementsByTagNameNS(NS_W, 'moveFrom').length > 0
                        || paragraph.getElementsByTagNameNS(NS_W, 'moveTo').length > 0;
                    if (hasDel) {
                        error = {
                            code: 'UNSAFE_REVISION_NESTING',
                            message: 'Refusing to replace content with pending deletions; nesting revisions is unsafe.'
                        };
                    } else if (hasMove) {
                        error = {
                            code: 'UNSAFE_REVISION_NESTING',
                            message: 'Refusing to mutate content with move revisions until move lifecycle is designed.'
                        };
                    } else {
                        error = {
                            code: 'EXISTING_REVISIONS',
                            message: 'Target paragraph contains tracked changes and existingRevisions is "reject-input".'
                        };
                    }
                }
            }

            if (!error && operation.operationKind === 'redline') {
                const boundaryCheck = validateParagraphBoundaryMutation(paragraph, operation.modified, options);
                if (!boundaryCheck.valid) {
                    error = {
                        code: boundaryCheck.code,
                        message: boundaryCheck.message
                    };
                }
            }

            results.push({
                index: index + 1,
                type: sourceOperation?.type || 'redline',
                operationType: operation.operationKind,
                status: error ? 'error' : 'ready',
                authorUsed,
                ...metadata,
                anchor: anchor == null ? null : {
                    text: anchor,
                    found: anchorFound,
                    ...(anchorResolution?.found ? {
                        resolvedBy: anchorResolution.resolvedBy,
                        start: anchorResolution.start,
                        end: anchorResolution.end
                    } : {}),
                    ...(!anchorResolution?.found && Array.isArray(anchorResolution?.error?.candidates)
                        ? { candidates: anchorResolution.error.candidates }
                        : {})
                },
                hasRevisions,
                existingRevisions: existingPolicy,
                ...(resolved?.warnings?.length ? { warnings: resolved.warnings } : {}),
                ...(error ? { error } : {})
            });
        } catch (error) {
            results.push({
                index: index + 1,
                type: sourceOperation?.type || 'redline',
                operationType: operation.operationKind,
                status: 'error',
                authorUsed,
                error: normalizedError(error)
            });
        }
    }

    const conflicts = batchCompilation.conflicts;

    const enrichedResults = results.map(result => result.error ? {
        ...result,
        error: normalizedError(result.error, {
            operationIndex: result.index,
            ...(sourceOperations[result.index - 1]?.operationId
                ? { operationId: sourceOperations[result.index - 1].operationId }
                : {})
        })
    } : result);
    const enrichedConflicts = conflicts.map(conflict => normalizedError(conflict));
    const hasErrors = enrichedResults.some(result => result.status === 'error');
    return {
        valid: !hasErrors && enrichedConflicts.length === 0,
        status: !hasErrors && enrichedConflicts.length === 0 ? 'ok' : 'error',
        results: enrichedResults,
        conflicts: enrichedConflicts,
        authorsUsed: Array.from(authorsUsed),
        requiredArtifacts: {
            comments: commentsRequired,
            numbering: numberingRequired
        }
    };
}
