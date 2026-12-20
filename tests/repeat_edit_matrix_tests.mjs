// Run directly for the portable checks. scripts/word-com-repeat-edits.ps1 uses the
// same tracked outputs and independently checks the expected views in desktop Word.
import './setup-xml-provider.mjs';
import assert from 'node:assert/strict';
import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import JSZip from 'jszip';
import { acceptTrackedChangesInOoxml, rejectTrackedChangesInOoxml, parseOoxmlSafe } from '../index.js';
import { applyOperationsToDocumentXml } from '../services/standalone-operation-runner.js';
import { wordRevisionParagraphTexts } from '../core/word-revision-semantics.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const base = 'Maple Clinic collects information today.';
const target = exactText => ({ exactText });
const redline = (text, modified) => ({ type: 'redline', target: target(text), modified, structuredContent: false });
const replace = (text, find, replacement) => ({ type: 'replace', target: target(text), replacements: [{ find, replace: replacement }] });
const format = (textToFormat, properties, text = base) => ({ type: 'format', target: target(text), textToFormat, properties });
const bold = format('Maple Clinic', { bold: true });
const align = text => ({ type: 'paragraph-format', target: target(text), properties: { alignment: 'center' } });
const changed = base.replace('collects', 'gathers');
const appendix = ['First.', 'Middle.', 'Last.'];
const append = redline(base, [base, ...appendix].join('\n'));
const cases = [];
for (const removed of [base, ...appendix]) {
    cases.push({
        name: 'append-delete-' + removed.split(/[ .]/)[0],
        stages: [append, { type: 'delete', target: target(removed) }],
        accepted: [base, ...appendix].filter(line => line !== removed)
    });
}
cases.push(
    { name: 'append-edit', stages: [append, redline(base, changed)], accepted: [changed, ...appendix] },
    { name: 'bold-outside', stages: [bold, replace(base, 'collects', 'gathers')], accepted: [changed], bold: 'Maple Clinic' },
    { name: 'bold-inside', stages: [bold, replace(base, 'Maple', 'Oak')], accepted: [base.replace('Maple', 'Oak')], bold: 'Oak Clinic' },
    { name: 'bold-overlap', stages: [bold, format('Maple Clinic collects', { bold: true })], accepted: [base], bold: 'Maple Clinic collects' },
    { name: 'bold-off', stages: [bold, format('Maple Clinic', { bold: false })], accepted: [base] },
    { name: 'bold-italic', stages: [bold, format('Clinic', { italic: true })], accepted: [base], bold: 'Maple Clinic', italic: 'Clinic' },
    { name: 'mixed', stages: [replace(base, 'collects', 'gathers'), format('Maple Clinic', { bold: true }, changed), align(changed),
        replace(changed, 'today', 'now')], accepted: [changed.replace('today', 'now')], bold: 'Maple Clinic', center: true },
    { name: 'batch', stages: [[redline(base, changed), redline(changed, changed.replace('today', 'now'))]], accepted: [changed.replace('today', 'now')] }
);

function checkIds(result, label) {
    const ids = [...result.documentXml.matchAll(/<w:(?:ins|del|rPrChange|pPrChange)\b[^>]*\bw:id="(\d+)"/g)].map(match => match[1]);
    assert.equal(new Set(ids).size, ids.length, label);
    assert.doesNotMatch(result.documentXml, /w:id="\d+"[^>]*\bw:id="/, label);
    assert.equal(result.receipts.length, result.results.length, label);
    for (const receipt of result.receipts) {
        for (const item of receipt.revisionItems) assert.ok(ids.includes(item.id), label + ' missing revision ' + item.id);
    }
}

function checkView(xml, view, expected, label) {
    const resolve = view === 'accepted' ? acceptTrackedChangesInOoxml : rejectTrackedChangesInOoxml;
    const resolved = resolve(xml, { allAuthors: true });
    assert.notEqual(resolved.status, 'error', label);
    assert.doesNotMatch(resolved.oxml, /<w:(?:ins|del|rPrChange|pPrChange)\b/, label);
    const doc = parseOoxmlSafe(resolved.oxml).doc;
    assert.deepEqual(wordRevisionParagraphTexts(parseOoxmlSafe(xml).doc, view), expected.lines, label);
    assert.deepEqual(wordRevisionParagraphTexts(doc, 'accepted'), expected.lines, label);
    const elements = (parent, tag) => Array.from(parent.getElementsByTagNameNS(W, tag));
    for (const [i, paragraph] of elements(doc, 'p').entries()) {
        const centered = elements(paragraph, 'jc')[0]?.getAttribute('w:val') === 'center';
        assert.equal(centered, expected.center && i === 1, label);
        for (const [tag, part] of [['b', expected.bold], ['i', expected.italic]]) {
            let offset = 0;
            const start = part && i === 1 ? expected.lines[i].indexOf(part) : -1;
            if (part && i === 1) assert.notEqual(start, -1, label);
            for (const run of elements(paragraph, 'r')) {
                const property = elements(run, tag)[0];
                const on = !!property && !['0', 'false', 'off'].includes(property.getAttribute('w:val'));
                for (const char of elements(run, 't').map(node => node.textContent).join('')) {
                    assert.equal(on, start >= 0 && offset >= start && offset < start + part.length, label + ' ' + tag + ' near ' + char);
                    offset++;
                }
            }
        }
    }
}

async function saveForWord(dir, name, xml, views) {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    zip.file('word/document.xml', xml);
    await writeFile(join(dir, name + '.docx'), await zip.generateAsync({ type: 'nodebuffer' }));
    await writeFile(join(dir, name + '.json'), JSON.stringify(views));
}

// Keep the COM lane small. The portable lane also crosses text revision kinds with
// delivery policies, editing a separate word so foreign changes must survive.
if (process.argv[2] !== '--word-dir') {
    for (const [kind, first] of Object.entries({
        insertion: base.replace('today', 'today only'),
        deletion: base.replace(' today', ''),
        replacement: changed
    })) {
        for (const author of ['Alice', 'Bob']) {
            for (const policy of [undefined, 'auto', 'slice-cross-author']) {
                const updated = first.replace('Maple', 'Oak');
                for (const [op, final, style] of [
                    [redline(first, updated), updated],
                    [replace(first, 'Maple', 'Oak'), updated],
                    [format('Maple', { bold: true }, first), first, { bold: 'Maple' }],
                    [align(first), first, { center: true }]
                ]) {
                    const refused = author === 'Bob' && !policy && (op.type === 'redline' || op.type === 'replace');
                    cases.push({
                        name: [kind, author, policy || 'default', op.type].join('-'),
                        stages: [redline(base, first), op],
                        accepted: [refused ? first : final],
                        author, policy, refused, ...style
                    });
                }
            }
        }
    }
    for (const test of [...cases]) cases.push({ ...test, name: test.name + '-final', final: true });
}

for (const test of cases) {
    const tail = test.final ? [] : ['After.'];
    const lines = ['Before.', base, ...tail];
    let xml = '<w:document xmlns:w="' + W + '"><w:body>' + lines.map(t => '<w:p><w:r><w:t>' + t + '</w:t></w:r></w:p>').join('') + '</w:body></w:document>';
    for (const [i, stage] of test.stages.entries()) {
        const ops = Array.isArray(stage) ? stage : [stage];
        const author = i && test.author ? test.author : 'Alice';
        const options = { atomic: true, strictTargets: true };
        if (i && test.policy) options.existingRevisions = test.policy;
        const result = await applyOperationsToDocumentXml(xml, ops, author, {}, options);
        if (i && test.refused) {
            assert.equal(result.results[0].error?.code, 'EXISTING_REVISIONS', test.name);
            assert.equal(result.documentXml, xml, test.name);
            continue;
        }
        assert.equal(result.status, 'ok', test.name + ' ' + JSON.stringify(result.results[0].error));
        checkIds(result, test.name);
        xml = result.documentXml;
    }
    const views = {
        accepted: { lines: ['Before.', ...test.accepted, ...tail], center: !!test.center, bold: test.bold, italic: test.italic },
        rejected: { lines, center: false }
    };
    for (const [view, expected] of Object.entries(views)) checkView(xml, view, expected, test.name + ' ' + view);
    if (process.argv[2] === '--word-dir') await saveForWord(process.argv[3], test.name, xml, views);
}
console.log('PASS: ' + cases.length + ' repeat edits');
