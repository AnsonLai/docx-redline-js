/**
 * Edits that used to lose or hide something:
 *  - a body edit that changes a Word field applies with a FIELD_CHANGED warning;
 *  - the author's own pending table, row and cell property changes survive a whole-table redline;
 *  - another reviewer's pending run/paragraph formatting no longer blocks a text edit under the default policy;
 *  - deleting the last comment removes the comment parts from the package.
 */
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { applyRedlineToOxml, rejectTrackedChangesInOoxml, acceptTrackedChangesInOoxml } from '../index.js';
import { applyOperationsToDocumentXml } from '../services/standalone-operation-runner.js';
import { preflightOperations } from '../services/operation-preflight.js';
import { parseOoxmlSafe } from '../adapters/xml-adapter.js';
import { zipDocx } from '../document/zip-archive.js';
import { openDocx } from '../node/index.js';
import { unzipEntries } from '../scripts/lib/zip-reader.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const D = 'w:date="2026-01-01T00:00:00Z"';
const run = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const docOf = body => `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`;
const parse = xml => parseOoxmlSafe(xml, 'text/xml').doc;
const all = (xml, name) => Array.from(parse(xml).getElementsByTagNameNS(W, name));
const textOf = xml => all(xml, 'p').map(p => Array.from(p.getElementsByTagNameNS(W, 't')).map(t => t.textContent).join('')).join('\n');
const accept = xml => acceptTrackedChangesInOoxml(xml, { allAuthors: true }).oxml;
const reject = xml => rejectTrackedChangesInOoxml(xml, { allAuthors: true }).oxml;
const apply = (xml, operations, author = 'A', options = {}) => applyOperationsToDocumentXml(xml, [].concat(operations), author, {}, { strictTargets: true, atomic: true, ...options });
const uniqueIds = xml => {
    const ids = ['ins', 'del', 'rPrChange', 'pPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange'].flatMap(name => all(xml, name).map(n => n.getAttribute('w:id')));
    assert.equal(new Set(ids).size, ids.length, `revision ids are unique: ${ids}`);
};
async function test(name, body) {
    try { await body(); } catch (error) { error.message = `${name}: ${error.message}`; throw error; }
}

// --- 1. Fields ------------------------------------------------------------------------------
const ref = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('Section 4.2')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const refDoc = docOf(`<w:p>${run('See ')}${ref}${run(' for details.')}</w:p><w:p>${run('End.')}</w:p>`);
const refTarget = { exactText: 'See Section 4.2 for details.' };
const simpleDoc = docOf(`<w:p>${run('Page ')}<w:fldSimple w:instr=" PAGE ">${run('7')}</w:fldSimple>${run(' of many')}</w:p>`);
const fieldWarnings = result => (result.results[0].warnings || []).filter(w => /^FIELD_CHANGED/.test(w));

for (const [name, xml, op, field] of [
    ['REF result', refDoc, { type: 'replace', target: refTarget, replacements: [{ find: '4.2', replace: '4.3' }] }, 'REF'],
    ['fldSimple result', simpleDoc, { type: 'replace', target: { exactText: 'Page 7 of many' }, replacements: [{ find: '7', replace: '8' }] }, 'PAGE'],
    ['deleted paragraph', refDoc, { type: 'delete', target: refTarget }, 'REF']
]) {
    await test(`field: ${name}`, async () => {
        const result = await apply(xml, op);
        assert.equal(result.results[0].error, undefined);
        assert.equal(result.hasChanges, true);
        assert.equal(fieldWarnings(result).length, 1, JSON.stringify(result.results[0].warnings));
        assert.match(fieldWarnings(result)[0], new RegExp(`\\(${field}\\)`));
        assert.ok(result.results[0].receipt.warnings.some(w => /^FIELD_CHANGED/.test(w)), 'the receipt carries it too');
        assert.equal(textOf(reject(result.documentXml)), textOf(xml));
    });
}
await test('field: untracked result edit', async () => {
    const result = await apply(refDoc, { type: 'replace', target: refTarget, replacements: [{ find: '4.2', replace: '4.3' }] }, 'A', { generateRedlines: false });
    assert.equal(fieldWarnings(result).length, 1);
});
for (const [name, xml, op] of [
    ['text next to a complex field', refDoc, { type: 'replace', target: refTarget, replacements: [{ find: 'details', replace: 'particulars' }] }],
    ['text next to fldSimple', simpleDoc, { type: 'replace', target: { exactText: 'Page 7 of many' }, replacements: [{ find: 'many', replace: 'several' }] }],
    ['another paragraph', refDoc, { type: 'replace', target: { exactText: 'End.' }, modified: 'Finish.' }],
    ['a comment', refDoc, { type: 'comment', target: refTarget, commentContent: 'Check' }]
]) {
    await test(`field: no warning for ${name}`, async () => {
        const result = await apply(xml, op);
        assert.equal(result.hasChanges, true, JSON.stringify(result.results[0].error));
        assert.deepEqual(fieldWarnings(result), []);
    });
}

// --- 2. Own pending table formatting ---------------------------------------------------------
const tcChange = (id, author = 'A') => `<w:tcPr><w:tcW w:w="100" w:type="dxa"/><w:shd w:val="clear" w:fill="FF000${id}"/><w:tcPrChange w:id="${id}" w:author="${author}" ${D}><w:tcPr><w:tcW w:w="100" w:type="dxa"/></w:tcPr></w:tcPrChange></w:tcPr>`;
const cell = (text, tcPr = '') => `<w:tc>${tcPr}<w:p>${run(text)}</w:p></w:tc>`;
const trChange = id => `<w:trPr><w:cantSplit/><w:trPrChange w:id="${id}" w:author="A" ${D}><w:trPr><w:tblHeader/></w:trPr></w:trPrChange></w:trPr>`;
const tableDoc = docOf(`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:jc w:val="center"/><w:tblPrChange w:id="9" w:author="A" ${D}><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid>`
    + `<w:tr>${cell('H1', tcChange(1))}${cell('H2')}</w:tr><w:tr>${cell('a')}${cell('b', tcChange(2))}</w:tr><w:tr>${trChange(7)}${cell('c', tcChange(3))}${cell('d')}</w:tr></w:tbl><w:p>${run('End')}</w:p>`);
const cellOfChange = (xml, id) => {
    const change = all(xml, 'tcPrChange').find(n => n.getAttribute('w:id') === id);
    const tc = change?.parentNode.parentNode;
    return tc && Array.from(tc.getElementsByTagNameNS(W, '*')).filter(n => n.localName === 't' || n.localName === 'delText').map(n => n.textContent).join('|');
};
for (const [name, modified, accepted] of [
    ['cell edit', '| H1 | H2 |\n| --- | --- |\n| a | B2 |\n| c | d |', 'H1\nH2\na\nB2\nc\nd\nEnd'],
    ['row added', '| H1 | H2 |\n| --- | --- |\n| a | b |\n| c | d |\n| e | f |', 'H1\nH2\na\nb\nc\nd\ne\nf\nEnd'],
    ['row removed', '| H1 | H2 |\n| --- | --- |\n| a | b |', 'H1\nH2\na\nb\nEnd']
]) {
    await test(`table: ${name}`, async () => {
        const result = await apply(tableDoc, { type: 'redline', target: { exactText: 'H1' }, modified });
        assert.equal(result.hasChanges, true, JSON.stringify(result.results[0].error));
        const xml = result.documentXml;
        for (const [tag, ids] of [['tblPrChange', ['9']], ['trPrChange', ['7']], ['tcPrChange', ['1', '2', '3']]]) {
            assert.deepEqual(all(xml, tag).map(n => n.getAttribute('w:id')), ids, tag);
        }
        assert.match(cellOfChange(xml, '1'), /H1/);
        assert.match(cellOfChange(xml, '2'), /b/);
        assert.match(cellOfChange(xml, '3'), /c/);
        // CT_TrPr: the change comes last, and a row deletion belongs to the row, not to its old properties.
        const trPr = all(xml, 'trPrChange')[0].parentNode;
        assert.equal(Array.from(trPr.childNodes).filter(n => n.nodeType === 1).at(-1).localName, 'trPrChange');
        if (name === 'row removed') assert.ok(Array.from(trPr.childNodes).some(n => n.localName === 'del'));
        uniqueIds(xml);
        assert.equal(textOf(accept(xml)), accepted);
        assert.equal(all(accept(xml), 'jc').length, 1, 'Accept All keeps the centred table');
        const rejected = reject(xml);
        assert.equal(textOf(rejected), textOf(tableDoc));
        assert.equal(all(rejected, 'jc').length, 0, 'Reject All restores the old table properties');
        assert.equal(all(rejected, 'shd').length, 0, 'Reject All restores the old cell properties');
    });
}
await test('table: added and removed columns leave cell changes where they were', async () => {
    for (const modified of ['| H1 | H2 | H3 |\n| --- | --- | --- |\n| a | b2 | x |\n| c | d | y |', '| H1 |\n| --- |\n| a2 |\n| c |']) {
        const result = await apply(tableDoc, { type: 'redline', target: { exactText: 'H1' }, modified });
        if (!result.hasChanges) { assert.equal(result.documentXml, tableDoc); continue; }
        assert.match(cellOfChange(result.documentXml, '1'), /H1/);
        assert.match(cellOfChange(result.documentXml, '2'), /b/);
        assert.match(cellOfChange(result.documentXml, '3'), /c/);
        assert.equal(textOf(reject(result.documentXml)), textOf(tableDoc));
    }
});
await test('table: old merge properties inside a pending change are not read as current', async () => {
    const xml = tableDoc.replace(tcChange(1), `<w:tcPr><w:tcW w:w="100" w:type="dxa"/><w:tcPrChange w:id="1" w:author="A" ${D}><w:tcPr><w:tcW w:w="100" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr></w:tcPrChange></w:tcPr>`);
    const result = await apply(xml, { type: 'redline', target: { exactText: 'a' }, modified: '| H1 | H2 |\n| --- | --- |\n| a | B2 |\n| c | d |' });
    assert.equal(textOf(accept(result.documentXml)), 'H1\nH2\na\nB2\nc\nd\nEnd');
    assert.equal(textOf(reject(result.documentXml)), textOf(xml));
});
await test("table: another reviewer's table properties are still refused", async () => {
    const xml = tableDoc.replaceAll('w:author="A"', 'w:author="B"');
    const result = await apply(xml, { type: 'redline', target: { exactText: 'H1' }, modified: '| H1 | H2 |\n| --- | --- |\n| a | B2 |\n| c | d |' });
    assert.equal(result.results[0].error?.code, 'EXISTING_REVISIONS');
    assert.equal(result.documentXml, xml);
});

// --- 3. Another reviewer's pending formatting ------------------------------------------------
const bold = (id, author = ` w:author="B"`) => `<w:b/><w:rPrChange w:id="${id}"${author} ${D}><w:rPr/></w:rPrChange>`;
const TEXT = 'Vendor shall deliver the goods promptly.';
const formatted = docOf(`<w:p>${run('Vendor ')}${run('shall deliver', bold(41))}${run(' the goods promptly.')}</w:p><w:p>${run('End.')}</w:p>`);
const aligned = docOf(`<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="42" w:author="B" ${D}><w:pPr/></w:pPrChange></w:pPr>${run(TEXT)}</w:p><w:p>${run('End.')}</w:p>`);
const target = { exactText: TEXT };
const cases = [
    ['elsewhere', { type: 'replace', target, replacements: [{ find: 'promptly', replace: 'at once' }] }, 'Vendor shall deliver the goods at once.'],
    ['inside the run', { type: 'replace', target, replacements: [{ find: 'deliver', replace: 'supply' }] }, 'Vendor shall supply the goods promptly.'],
    ['whole run', { type: 'replace', target, replacements: [{ find: 'shall deliver', replace: 'must supply' }] }, 'Vendor must supply the goods promptly.'],
    ['full redline', { type: 'redline', target, modified: 'Supplier shall now deliver the goods.' }, 'Supplier shall now deliver the goods.'],
    ['delete', { type: 'delete', target }, null]
];
for (const [kind, xml, tag, id] of [['run', formatted, 'rPrChange', '41'], ['paragraph', aligned, 'pPrChange', '42']]) {
    for (const [name, op, accepted] of cases) {
        await test(`foreign ${kind} formatting: ${name}`, async () => {
            const preflight = preflightOperations(xml, [op], 'A', { strictTargets: true });
            assert.notEqual(preflight.results[0].status, 'error', JSON.stringify(preflight.results[0].error));
            const result = await apply(xml, op);
            assert.equal(result.hasChanges, true, JSON.stringify(result.results[0].error));
            const out = result.documentXml;
            assert.ok(all(out, tag).some(n => n.getAttribute('w:id') === id && n.getAttribute('w:author') === 'B'), 'the change is still there');
            for (const change of all(out, tag)) {
                assert.equal(change.getAttribute('w:author'), 'B');
                for (let node = change.parentNode; node; node = node.parentNode) assert.notEqual(node.localName, 'ins', 'new text does not carry it');
            }
            uniqueIds(out);
            if (accepted) assert.equal(textOf(accept(out)), `${accepted}\nEnd.`);
            else assert.ok(!textOf(accept(out)).includes('Vendor'));
            assert.equal(textOf(reject(out)), textOf(xml));
            assert.equal(all(reject(out), kind === 'run' ? 'b' : 'jc').length, 0);
        });
    }
}
await test('foreign formatting: a second edit by the same author still applies', async () => {
    const first = await apply(formatted, cases[1][1]);
    const second = await apply(first.documentXml, { type: 'replace', target: { exactText: cases[1][2] }, replacements: [{ find: 'promptly', replace: 'soon' }] });
    assert.equal(second.hasChanges, true, JSON.stringify(second.results[0].error));
    assert.equal(textOf(accept(second.documentXml)), 'Vendor shall supply the goods soon.\nEnd.');
    assert.equal(textOf(reject(second.documentXml)), textOf(formatted));
});
await test('foreign formatting: unattributed formatting is preserved the same way', async () => {
    const result = await apply(formatted.replace(' w:author="B"', ''), cases[0][1]);
    assert.equal(result.hasChanges, true, JSON.stringify(result.results[0].error));
    assert.equal(all(result.documentXml, 'rPrChange').length, 1);
});
await test('foreign formatting: string API', async () => {
    const paragraph = `<w:p xmlns:w="${W}">${run('Vendor ')}${run('shall deliver', bold(41))}</w:p>`;
    const result = await applyRedlineToOxml(paragraph, 'Vendor shall deliver', 'Vendor shall supply', { author: 'A' });
    assert.equal(result.hasChanges, true, JSON.stringify(result.error));
    assert.match(result.oxml, /w:rPrChange w:id="41"/);
});
await test('foreign formatting: any other foreign change still refuses', async () => {
    const mixed = formatted.replace(run(' the goods promptly.'), `<w:ins w:id="50" w:author="B" ${D}>${run(' the goods promptly.')}</w:ins>`);
    const result = await apply(mixed, cases[1][1]);
    assert.equal(result.results[0].error?.code, 'EXISTING_REVISIONS');
    // The other reviewer's text change may also sit in a later paragraph of a range, or in another cell.
    const range = formatted.replace(run('End.'), `<w:ins w:id="51" w:author="B" ${D}>${run('End.')}</w:ins>`);
    const ranged = await apply(range, { type: 'redline', target: { exactText: TEXT, index: 1 }, targetEnd: { exactText: 'End.', index: 2 }, modified: 'One.\nTwo.' });
    assert.equal(ranged.results[0].error?.code, 'EXISTING_REVISIONS', JSON.stringify(ranged.results[0]));
    assert.equal(ranged.documentXml, range);
    const table = docOf(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1"/><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:tc><w:p>${run('H1', bold(60))}</w:p></w:tc><w:tc><w:p><w:ins w:id="61" w:author="B" ${D}>${run('H2')}</w:ins></w:p></w:tc></w:tr></w:tbl><w:p/>`);
    const tabled = await apply(table, { type: 'redline', target: { exactText: 'H1' }, modified: '| H1 | H3 |\n| --- | --- |' });
    assert.equal(tabled.results[0].error?.code, 'EXISTING_REVISIONS', JSON.stringify(tabled.results[0]));
    assert.equal(tabled.documentXml, table);
});
await test('foreign formatting: structural edits keep the change or refuse', async () => {
    const table = docOf(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1"/><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:tc><w:p>${run('H1', bold(60))}</w:p></w:tc><w:tc><w:p>${run('H2')}</w:p></w:tc></w:tr></w:tbl><w:p/>`);
    for (const [xml, op, id] of [
        [table, { type: 'redline', target: { exactText: 'H1' }, modified: '| H1 | H3 |\n| --- | --- |' }, '60'],
        [table, { type: 'redline', target: { exactText: 'H1' }, modified: '| X1 | H2 |\n| --- | --- |' }, '60'],
        [formatted, { type: 'redline', target, modified: '- One\n- Two' }, '41'],
        [formatted, { type: 'redline', target, modified: '| a | b |\n| --- | --- |\n| c | d |' }, '41'],
        [aligned, { type: 'redline', target, modified: '1. One\n2. Two' }, '42'],
        [formatted, { type: 'redline', target, modified: 'Vendor **shall** _deliver_ the goods promptly.' }, '41']
    ]) {
        const result = await apply(xml, op);
        const code = result.results[0].error?.code;
        if (code) {
            assert.equal(code, 'EXISTING_REVISIONS', `${op.modified}: ${code} ${result.results[0].error.message}`);
            assert.equal(result.documentXml, xml);
        } else {
            assert.match(result.documentXml, new RegExp(`PrChange[^>]*w:id="${id}"`), op.modified);
            assert.equal(textOf(reject(result.documentXml)), textOf(xml));
        }
    }
});

await test('table from a paragraph whose runs end with spaces', async () => {
    const xml = docOf(`<w:p>${run('Vendor ')}${run('delivers.')}</w:p><w:p/>`);
    const result = await apply(xml, { type: 'redline', target: { exactText: 'Vendor delivers.' }, modified: '| a | b |\n| --- | --- |\n| c | d |' });
    assert.equal(result.hasChanges, true, JSON.stringify(result.results[0].error));
    assert.equal(textOf(reject(result.documentXml)), textOf(xml));
});

// --- 4. Comment parts --------------------------------------------------------------------------
const commentNames = bytes => [...unzipEntries(bytes).keys()].filter(name => /comments/i.test(name));
await test('comments: deleting the last comment removes every comment part', async () => {
    const source = readFileSync(new URL('./fixtures/word-authored/threaded-comments.docx', import.meta.url));
    assert.equal(commentNames(source).length, 4);

    const partial = await openDocx(source).deleteComments({ ids: [2] });
    assert.equal(partial.status, 'ok', partial.error?.message);
    assert.equal(commentNames(partial.toBuffer()).length, 4, 'parts stay while comments remain');

    const doc = openDocx(source);
    const result = await doc.deleteComments({ allAuthors: true });
    assert.equal(result.status, 'ok', result.error?.message);
    assert.equal(result.commentsRemoved, 3);
    const entries = unzipEntries(result.toBuffer());
    assert.deepEqual(commentNames(result.toBuffer()), []);
    for (const name of ['[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/document.xml']) assert.doesNotMatch(entries.get(name).toString('utf8'), /comment/i, name);
    for (const name of ['word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml']) assert.ok(result.artifactsChanged.includes(name), name);
    // Everything else the package lists still exists.
    for (const [, target] of entries.get('word/_rels/document.xml.rels').toString('utf8').matchAll(/Target="([^"]+)"/g)) {
        if (!/^\w+:/.test(target)) assert.ok(entries.has(`word/${target}`), target);
    }
    // The same document accepts a new comment.
    const paragraph = doc.inspect().paragraphs.find(p => p.text);
    const again = await doc.applyOperations([{ type: 'comment', target: { exactText: paragraph.text, index: paragraph.index }, commentContent: 'New' }], { author: 'A' });
    assert.equal(again.status, 'ok', again.error?.message);
    assert.equal(openDocx(again.toBuffer()).inspect().comments.length, 1);
});
await test('comments: a package without a relationships part of its own', async () => {
    const pkg = zipDocx({
        '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
        '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        'word/document.xml': docOf(`<w:p>${run('Alpha one.')}</w:p>`)
    });
    const doc = openDocx(pkg);
    const added = await doc.applyOperations([{ type: 'comment', target: { exactText: 'Alpha one.' }, commentContent: 'Note' }], { author: 'A' });
    assert.equal(added.status, 'ok', added.error?.message);
    const removed = await doc.deleteComments({ allAuthors: true });
    assert.equal(removed.status, 'ok', removed.error?.message);
    assert.deepEqual(commentNames(removed.toBuffer()), []);
});

console.log('PASS: field warnings, table formatting, foreign formatting, comment parts');
