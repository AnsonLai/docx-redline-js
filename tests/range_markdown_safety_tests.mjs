import assert from 'node:assert/strict';
import { applyRedlineToOxml } from '../index.js';
import { applyOperationsToDocumentXml } from '../services/standalone-operation-runner.js';
import { parseOoxmlSafe } from '../adapters/xml-adapter.js';
import { wordRevisionParagraphTexts } from '../core/word-revision-semantics.js';

const source = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
    + '<w:p><w:r><w:t>**literal**</w:t></w:r></w:p><w:p><w:r><w:t>Old tail</w:t></w:r></w:p></w:body></w:document>';
const original = '**literal**\nOld tail';
const code = 'UNCHANGED_PARAGRAPH_MARKDOWN';
for (const modified of ['**literal**\nNew tail', 'Intro\n**literal**\nNew tail']) {
    for (const generateRedlines of [true, false]) {
        const result = await applyRedlineToOxml(source, original, modified, { generateRedlines });
        assert.equal(result.error?.code, code);
        assert.equal(result.oxml, source);
        assert.equal(result.hasChanges, false);
    }
}
for (const range of [{ target: original }, { target: '**literal**', targetEnd: 'Old tail' }]) {
    const result = await applyOperationsToDocumentXml(source, [
        { type: 'redline', ...range, modified: '**literal**\nNew tail' }
    ], 'Reviewer');
    assert.equal(result.results[0].error?.code, code);
    assert.equal(result.results[0].error.recovery.action, 'narrow_range');
    assert.equal(result.documentXml, source);
}
const narrowed = await applyOperationsToDocumentXml(source, [
    { type: 'redline', target: 'Old tail', modified: '**New** tail' }
], 'Reviewer');
assert.equal(narrowed.status, 'ok');
const root = parseOoxmlSafe(narrowed.documentXml).doc;
assert.deepEqual(wordRevisionParagraphTexts(root, 'accepted'), ['**literal**', 'New tail']);
assert.deepEqual(wordRevisionParagraphTexts(root, 'rejected'), original.split('\n'));
console.log('PASS: range Markdown safety');
